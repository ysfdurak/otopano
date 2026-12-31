'use strict';
/* Sayfa seçimi, veriyle dışa aktarma, harita, QR ve barkod, renge göre sayma, ek formüller */

/* ---------- Excel sayfası seçimi: seçilmeyen sayfa hiç işlenmez ---------- */
function bookFrom(fileName,wb,prev){
  const meta=(wb.Workbook&&wb.Workbook.Sheets)||[];
  const sheets=wb.SheetNames.map(name=>{
    const ws=wb.Sheets[name],m=meta.find(x=>x.name===name);
    const out={num:0,name,hidden:!!(m&&m.Hidden),rows:0,cols:0,head:[],sig:null,usable:false,chosen:false};
    if(!ws||!ws['!ref']) return out;
    const r=XLSX.utils.decode_range(ws['!ref']);
    out.rows=r.e.r-r.s.r+1;out.cols=r.e.c-r.s.c+1;
    /* Yalnız ilk satırlara bakılır: tablo varsa başlıklar çıkar, tamamı okunmaz */
    const lim={s:r.s,e:{r:Math.min(r.e.r,r.s.r+40),c:r.e.c}};
    const copy={'!ref':XLSX.utils.encode_range(lim)};
    for(let R=lim.s.r;R<=lim.e.r;R++)for(let C=lim.s.c;C<=lim.e.c;C++){const a=XLSX.utils.encode_cell({r:R,c:C});if(ws[a])copy[a]=ws[a]}
    try{
      copy['!merges']=(ws['!merges']||[]).filter(m=>m.s.r<=lim.e.r);
      const rr=sheetRows(copy);fillMerged(rr,rr.merges);const part=splitTables(rr)[0].rows;part.merged=0;
      const sh=shapeTable(part,{file:fileName,sheet:name});
      if(sh&&sh.data.length){out.usable=true;out.num=sh.data.reduce((a,r)=>a+r.filter(v=>typeof v==='number').length,0);out.head=sh.names;out.sig=sh.names.map(fold).sort().join('|')}
    }catch(e){console.error(e)}
    return out;
  });
  const usable=sheets.filter(s=>s.usable&&!s.hidden);
  const old=prev?new Set(prev.sheets.filter(s=>s.chosen).map(s=>s.name)):null;
  sheets.forEach(s=>{if(old&&s.usable)s.chosen=old.has(s.name)});
  /* Aynı biçimdeki sayfalar (her ay, her şube ayrı sayfada) birlikte seçili gelir; yoksa kullanıcı yalnız ilk ayı görürdü */
  if(usable.length&&!sheets.some(s=>s.chosen)){const n=new Map();usable.forEach(s=>n.set(s.sig,(n.get(s.sig)||0)+1));
    const best=[...n.entries()].sort((a,b)=>b[1]-a[1])[0];if(best[1]>1) usable.forEach(s=>{s.chosen=s.sig===best[0]});else (usable.find(s=>s.num>=3)||usable[0]).chosen=true}   /* kapak ya da içindekiler sayfası değil, sayı taşıyan ilk sayfa */
  return {file:fileName,wb,sheets,ask:usable.length>1};
}
const PICK={from:'start'};
const pickNeeded=()=>Object.values(MODEL.books||{}).some(b=>b.ask&&!b.confirmed);
function openPicker(from){
  PICK.from=from;
  $('start').hidden=true;$('app').hidden=true;$('sheetPick').hidden=false;
  renderPicker();
  window.scrollTo(0,0);
}
function closePicker(){$('sheetPick').hidden=true}
function renderPicker(){
  const box=$('sheetPick');box.textContent='';
  const books=Object.values(MODEL.books||{});
  const others=MODEL.tables.filter(t=>!MODEL.books[t.file]);
  const chosenAll=books.flatMap(b=>b.sheets.filter(s=>s.chosen).map(s=>({b,s})));
  const n=chosenAll.length+others.filter(t=>t.on).length;
  /* Hangi seçili sayfalar birleşecek */
  const sigCount=new Map();
  if(MODEL.mergeSame!==false){
    chosenAll.forEach(({s})=>sigCount.set(s.sig,(sigCount.get(s.sig)||0)+1));
    others.filter(t=>t.on).forEach(t=>sigCount.set(t.sig,(sigCount.get(t.sig)||0)+1));
  }
  const inner=el('div',{class:'pickbox'},
    el('div',{class:'brand',text:'Otopano'}),
    el('h1',{text:'Hangi sayfalar kullanılsın?'}),
    el('p',{class:'finding',text:'Yalnız işaretlediklerin okunur, birleştirilir ve panoya girer. Diğerlerine dokunulmaz.'}));
  books.forEach(b=>{
    const usable=b.sheets.filter(s=>s.usable);
    inner.append(el('div',{class:'pickfile'},
      el('div',{class:'pickhead'},el('h2',{text:b.file}),
        usable.length>1?el('div',{class:'fxbtns'},
          el('button',{class:'btn',type:'button',text:'Tümünü seç',onclick:()=>{usable.forEach(s=>{s.chosen=true});renderPicker()}}),
          el('button',{class:'btn',type:'button',text:'Hiçbirini seçme',onclick:()=>{b.sheets.forEach(s=>{s.chosen=false});renderPicker()}})):null),
      b.sheets.map(s=>{
        const i=el('input',{type:'checkbox','aria-label':`${b.file} ${s.name}`,disabled:!s.usable,onchange:e=>{s.chosen=e.target.checked;renderPicker()}});i.checked=s.chosen;
        const tags=[];
        if(s.hidden) tags.push('gizli sayfa');
        if(!s.usable) tags.push('tablo bulunamadı');
        if(s.chosen&&(sigCount.get(s.sig)||0)>1) tags.push('aynı biçimdekilerle birleşir');
        return el('label',{class:'pickrow'+(s.usable?'':' off')},i,
          el('span',{class:'pickn'},el('b',{text:s.name}),tags.length?el('span',{class:'picktag',text:tags.join(', ')}):null),
          el('span',{class:'finding pickm',text:s.usable?`yaklaşık ${fmtInt(Math.max(0,s.rows-1))} satır, ${s.head.length} sütun`:''}),
          el('span',{class:'finding pickc',title:s.head.join(', '),text:s.head.slice(0,6).join(', ')+(s.head.length>6?' …':'')}));
      })));
  });
  if(others.length) inner.append(el('div',{class:'pickfile'},el('div',{class:'pickhead'},el('h2',{text:'Diğer dosyalar'})),
    others.map(t=>{
      const i=el('input',{type:'checkbox','aria-label':tableLabel(t),onchange:e=>{t.on=e.target.checked;renderPicker()}});i.checked=t.on;
      return el('label',{class:'pickrow'},i,el('span',{class:'pickn'},el('b',{text:t.file}),t.on&&(sigCount.get(t.sig)||0)>1?el('span',{class:'picktag',text:'aynı biçimdekilerle birleşir'}):null),
        el('span',{class:'finding pickm',text:`${fmtInt(t.data.length)} satır, ${t.names.length} sütun`}),el('span',{class:'finding pickc',text:t.names.slice(0,6).join(', ')}));
    })));
  const merge=el('input',{type:'checkbox',onchange:e=>{MODEL.mergeSame=e.target.checked;renderPicker()}});merge.checked=MODEL.mergeSame!==false;
  inner.append(el('label',{class:'toggle'},merge,el('span',{text:'Aynı biçimdeki seçili sayfaları alt alta birleştir'})),
    el('div',{class:'fxactions'},
      el('button',{class:'btn main',type:'button',disabled:n===0,text:n?`Devam et (${n})`:'Bir sayfa seç',onclick:commitBooks}),
      MODEL.tables.length?el('button',{class:'btn',type:'button',text:'Vazgeç',onclick:()=>{closePicker();$('app').hidden=false}}):
      el('button',{class:'btn',type:'button',text:'Vazgeç',onclick:()=>{MODEL.books={};closePicker();showStart()}})));
  box.append(inner);
}
function commitBooks(){
  Object.values(MODEL.books||{}).forEach(b=>{
    b.confirmed=true;
    b.sheets.forEach(s=>{
      const old=MODEL.tables.filter(t=>t.file===b.file&&(t.base||t.sheet)===s.name),cur=old[0];
      const drop=()=>old.forEach(t=>MODEL.tables.splice(MODEL.tables.indexOf(t),1));
      if(!s.chosen){
        drop();
        return;
      }
      if(cur&&b.loadedFrom===b.wb) return;
      const ts=makeTables(b.file,s.name,sheetRows(b.wb.Sheets[s.name]));
      if(!ts.length){s.chosen=false;s.usable=false;return}
      if(cur){ts[0].group=cur.group;ts[0].on=cur.on;drop()}
      MODEL.tables.push(...ts);
    });
    b.loadedFrom=b.wb;
  });
  if(!MODEL.tables.length){showStart();showError('Seçilen sayfalarda veri satırı bulunamadı.');closePicker();return}
  if(MODEL.mergeSame===false||MODEL.lastMerge===false) MODEL.tables.forEach(t=>{t.group=null});
  MODEL.lastMerge=MODEL.mergeSame!==false;
  closePicker();
  assignGroups();
  if(!MODEL.tables.some(t=>t.group===MODEL.active&&t.on)) MODEL.active=null;
  activate();
}

/* ---------- Veriyle birlikte dışa aktarma ---------- */
let APP_SOURCE=null;
let EMBED=null;
const embedTag=()=>'<script type="application/json" id="embedded'+'Data"></scr'+'ipt>';
function captureAppSource(){
  const e=$('embeddedData');
  const text=e?e.textContent:'';
  if(e) e.textContent='';
  APP_SOURCE='<!doctype html>\n'+document.documentElement.outerHTML;
  if(e) e.textContent=text;
  return text;
}
function tablesForExport(scope,perfOn){
  const groups=scope==='all'?groupsOn():[MODEL.active];
  /* Analiz başka tablolara bakıyorsa onlar da dosyaya girer */
  if(perfOn&&PERF.cfg) Object.keys(SRC_DEFS).forEach(k=>{const g=PERF.cfg[k]&&PERF.cfg[k].g;if(g&&!groups.includes(g)&&groupsOn().includes(g))groups.push(g)});
  const out=[];
  groups.forEach(g=>{
    const w=WS[g];
    if(w&&w.dirty&&w.key===tablesKey(g)){
      const r=wsToRaw(w);
      out.push({file:w.label,sheet:null,names:r.names,data:r.data,notes:[],sig:r.names.map(fold).sort().join('|'),group:g,on:true,sourceNames:r.sourceNames});
    }else MODEL.tables.filter(t=>t.on&&t.group===g).forEach(t=>out.push({file:t.file,sheet:t.sheet,names:t.names,data:t.data,notes:t.notes,sig:t.sig,group:g,on:true}));
  });
  return out;
}
function filteredTable(){
  const cols=STATE.columns,mask=computeMask(null),data=[];
  for(let i=0;i<STATE.N;i++){
    if(!mask[i]) continue;
    data.push(cols.map(c=>{const v=c.values[i];return v===null||v===undefined?null:c.type==='date'?isoDate(v):v}));
  }
  return [{file:STATE.fileName,sheet:null,names:cols.map(c=>c.name),data,notes:[],sig:cols.map(c=>fold(c.name)).sort().join('|'),group:MODEL.active,on:true,sourceNames:cols.filter(c=>c.source).map(c=>c.name)}];
}
function buildExportPayload(o){
  const filters={};
  const onlyFiltered=o.rows==='filtered';
  if(!onlyFiltered) Object.entries(STATE.filters).forEach(([k,s])=>{if(s.size)filters[k]=[...s]});
  return {v:1,id:Date.now(),title:STATE.fileName,viewer:!!o.viewer,active:MODEL.active,
    perf:!onlyFiltered&&PERF.cfg&&o.perf?PERF.cfg:null,
    tables:onlyFiltered?filteredTable():tablesForExport(o.scope,o.perf),
    opts:STATE.opts||null,
    layout:{specs:JSON.parse(JSON.stringify(STATE.specs)),overrides:STATE.overrides,aggs:STATE.aggOverride},
    ix:(()=>{const {show,...r}=STATE.ix;return {...r,asked:true}})(),
    bookmarks:bmList(),filters,
    dateFrom:onlyFiltered?null:STATE.dateFrom,dateTo:onlyFiltered?null:STATE.dateTo,datePreset:onlyFiltered?'all':STATE.datePreset};
}
function exportHtml(o){
  const tag=embedTag(),at=APP_SOURCE.indexOf(tag);
  if(at<0) throw new Error('Program kaynağı okunamadı.');
  const json=JSON.stringify(buildExportPayload(o)).replace(/</g,'\\u003c');
  const cut=tag.indexOf('></scr')+1;
  const html=APP_SOURCE.slice(0,at)+tag.slice(0,cut)+json+tag.slice(cut)+APP_SOURCE.slice(at+tag.length);
  const url=URL.createObjectURL(new Blob([html],{type:'text/html;charset=utf-8'}));
  const a=el('a',{download:safeName(STATE.fileName.replace(/\.[^.]+$/,''))+tt('-pano.html','-dashboard.html'),href:url});
  document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),4000);
  return html.length;
}
function renderExportBar(){
  const box=$('exportBar');if(!box) return;
  box.textContent='';
  if(!EXPORT_UI.open){box.hidden=true;return}
  box.hidden=false;
  const sel=(k,label,opts)=>{
    const s=el('select',{onchange:e=>{EXPORT_UI[k]=e.target.value;renderExportBar()}},opts.map(([v,t])=>el('option',{value:v,text:t})));s.value=EXPORT_UI[k];
    return el('label',{class:'fxf'},el('span',{text:label}),s);
  };
  const multi=groupsOn().length>1;
  const nRows=EXPORT_UI.rows==='filtered'?computeMask(null).reduce((a,b)=>a+b,0):null;
  box.append(el('div',{class:'fxhead'},el('h3',{text:'HTML olarak dışa aktar'}),el('button',{class:'btn',type:'button',text:'Kapat',onclick:()=>{EXPORT_UI.open=false;renderExportBar()}})),
    el('p',{class:'finding',text:'Tek dosya oluşur: pano, veri, filtreler, tooltip, drillthrough ve yer imleri içindedir. Başka programa veya internete gerek kalmadan açılır.'}),
    el('div',{class:'fxform'},
      sel('rows','Hangi satırlar',[['all','Bütün satırlar'],['filtered','Yalnız şu anki filtreye uyanlar']]),
      EXPORT_UI.rows==='all'&&multi?sel('scope','Hangi tablolar',[['active','Yalnız bu pano'],['all','Seçili bütün tablolar']]):null,
      sel('mode','Açan kişi ne yapabilsin',[['viewer','Yalnız görüntülesin ve filtrelesin'],['edit','Düzenleyebilsin']])),
    PERF.cfg&&EXPORT_UI.rows==='all'?el('div',{class:'fxform'},sel('perf','Enflasyon ve bütçe analizi',[['yes','Dosyaya ekle, kullandığı tablolarla birlikte'],['no','Ekleme']])):null,
    el('p',{class:'fxnote',text:tt(`Dosyayı alan herkes içindeki ${nRows===null?'bütün satırları':fmtInt(nRows)+' satırı'} görebilir.`,`Anyone who gets the file can see ${nRows===null?'all rows':fmtInt(nRows)+' rows'} in it.`)}),
    el('div',{class:'fxactions'},el('button',{class:'btn main',type:'button',text:'Dosyayı oluştur',onclick:()=>{
      try{
        const n=exportHtml({rows:EXPORT_UI.rows,scope:EXPORT_UI.scope,viewer:EXPORT_UI.mode==='viewer',perf:!!PERF.cfg&&EXPORT_UI.perf!=='no'});
        EXPORT_UI.note=`Dosya indirildi (${nf2.format(n/1048576)} MB).`;
      }catch(e){console.error(e);EXPORT_UI.note=`Oluşturulamadı: ${e.message}`}
      renderExportBar();
    }}),EXPORT_UI.note?el('span',{class:'fxnote',text:EXPORT_UI.note}):null));
}
const EXPORT_UI={open:false,rows:'all',scope:'active',mode:'viewer',perf:'yes',note:null};
function bootEmbedded(text){
  if(!text||!text.trim()) return false;
  let p;
  try{p=JSON.parse(text)}catch(e){console.error(e);return false}
  if(!p||!Array.isArray(p.tables)||!p.tables.length) return false;
  EMBED=p;
  MODEL.tables=p.tables.map(t=>({...t,id:++tableSeq}));
  MODEL.errors=[];MODEL.books={};
  MODEL.active=p.active&&MODEL.tables.some(t=>t.group===p.active)?p.active:MODEL.tables[0].group;
  STATE.opts=p.opts||null;
  if(p.viewer) document.documentElement.classList.add('viewer');
  if(p.perf){PERF.cfg=p.perf;PERF.open=false;document.documentElement.classList.add('hasperf')}
  document.title=`${p.title} - Otopano`;
  activate();
  return true;
}
/* İlk açılışta dosyadaki düzen yüklenir, alıcının sonraki değişiklikleri kendi tarayıcısında kalır */
function seedEmbedded(){
  if(!EMBED||EMBED.seeded) return;
  EMBED.seeded=true;
  const seenKey=STATE.key+':tohum';
  if(!store(seenKey)){
    store(seenKey,'1');
    store(STATE.key,JSON.stringify({specs:EMBED.layout.specs,overrides:EMBED.layout.overrides,aggs:EMBED.layout.aggs}));
    store(STATE.key+':ix',JSON.stringify(EMBED.ix));
    store(STATE.key+':yerimi',JSON.stringify(EMBED.bookmarks||[]));
  }
  EMBED.applyFilters=true;
}
function applyEmbeddedFilters(){
  if(!EMBED||!EMBED.applyFilters) return;
  EMBED.applyFilters=false;
  Object.entries(EMBED.filters||{}).forEach(([k,v])=>{if(STATE.byName.get(k)&&v.length)STATE.filters[k]=new Set(v)});
  if(EMBED.datePreset){STATE.dateFrom=EMBED.dateFrom;STATE.dateTo=EMBED.dateTo;STATE.datePreset=EMBED.datePreset}
}

/* ---------- Türkiye haritası ---------- */
const TR_REGIONS={Marmara:[10,11,16,17,22,34,39,41,54,59,77],Ege:[3,9,20,35,43,45,48,64],Akdeniz:[1,7,15,31,32,33,46,80],'İç Anadolu':[68,6,18,26,70,38,71,40,42,50,51,58,66],Karadeniz:[5,8,74,69,14,19,81,28,29,78,37,52,53,55,57,60,61,67],'Doğu Anadolu':[4,75,12,13,23,24,25,30,76,36,44,49,62,65],'Güneydoğu Anadolu':[2,72,21,27,79,47,56,63,73]};
const geoFold=s=>fold(cleanInvisible(String(s))).replace(/[^a-z0-9]/g,'').replace(/bolgesi$/,'').replace(/ili$/,'');
const GEO=(()=>{
  const il=new Map(),reg=new Map(),plateReg=new Map();
  Object.entries(TR_REGIONS).forEach(([r,ps])=>{reg.set(geoFold(r),r);ps.forEach(p=>plateReg.set(p,r))});
  reg.set('guneydogu','Güneydoğu Anadolu');reg.set('dogu','Doğu Anadolu');reg.set('icanadolu','İç Anadolu');
  TR_MAP.forEach(p=>il.set(geoFold(p.name),p));
  il.set('icel',il.get('mersin'));il.set('antep',il.get('gaziantep'));il.set('urfa',il.get('sanliurfa'));il.set('maras',il.get('kahramanmaras'));il.set('afyon',il.get('afyonkarahisar'));
  return {il,reg,plateReg};
})();
function geoKind(c){
  if(!c||!c.counts||c.type!=='category') return null;
  let i=0,r=0,n=0;
  for(const k of c.counts.keys()){n++;const f=geoFold(k);if(GEO.il.has(f))i++;if(GEO.reg.has(f))r++}
  if(!n) return null;
  if(r/n>=.6&&r>=2) return 'region';
  if(i/n>=.6&&i>=2) return 'il';
  return null;
}
const geoColumns=()=>STATE.columns.filter(c=>geoKind(c));
function buildMap(s,mask){
  const col=STATE.byName.get(s.x),m=measureOf(s),agg=m?s.agg:'count',kind=geoKind(col);
  const title=cap(`${measureName(s)}, ${s.x} haritası`);
  if(!kind) return {title,finding:`${s.x} sütunu il veya bölge adı içermiyor.`,empty:true};
  const scope=applyWhere(s,computeMask(s.x));
  const ents=[...groupBy(scope,col.values,m,agg).entries()].map(([k,a])=>({k,v:finish(a,agg),f:geoFold(k)}));
  if(!ents.length) return {title,empty:true};
  const byPlate=new Map(),miss=[];
  ents.forEach(e=>{
    if(kind==='il'){const p=GEO.il.get(e.f);if(p) byPlate.set(p.plateNumber,e);else miss.push(e.k)}
    else{const r=GEO.reg.get(e.f);if(r) TR_REGIONS[r].forEach(pl=>byPlate.set(pl,e));else miss.push(e.k)}
  });
  const vals=ents.filter(e=>typeof e.v==='number'&&!miss.includes(e.k)).map(e=>e.v);
  const mn=enKucuk(vals),mx=enBuyuk(vals);
  const P=pal(),ramp=P.ramp,steps=ramp.length,sel=STATE.filters[s.x];
  const fillOf=v=>{const t=mx>mn?(v-mn)/(mx-mn):.5;return ramp[Math.min(steps-1,Math.floor(t*steps))]};
  const svgNS='http://www.w3.org/2000/svg';
  const svg=document.createElementNS(svgNS,'svg');
  svg.setAttribute('viewBox',TR_VIEWBOX);svg.setAttribute('class','trmap');svg.setAttribute('role','img');
  svg.setAttribute('aria-label',title);
  const cv=col.values;
  TR_MAP.forEach(p=>{
    const e=byPlate.get(p.plateNumber),path=document.createElementNS(svgNS,'path');
    path.setAttribute('d',p.path);
    path.setAttribute('fill',e&&typeof e.v==='number'?fillOf(e.v):P.grid);
    path.setAttribute('stroke',P.surface);path.setAttribute('stroke-width','.7');
    if(sel&&sel.size&&e&&!sel.has(e.k)) path.setAttribute('opacity','.3');
    if(s.id!==undefined){
      htmlTip(s,path,()=>e?{title:kind==='il'?e.k:`${p.name}, ${e.k}`,main:fmtVal(e.v,m),mainLabel:m?s.y:'kayıt',hint:ixOf(s).drill?'Tıkla: filtrele veya detaya git':'Filtrelemek için tıkla'}:{title:p.name,rows:[['Veri','Yok']]});
      if(e){
        path.style.cursor='pointer';
        path.addEventListener('click',ev=>onPick(s,clickXY(ev),e.k,()=>toggleFilter(s.x,e.k),()=>drillRows(s,`${s.x} = ${e.k}`,i=>cv[i]===e.k,scope)));
      }
    }
    svg.append(path);
  });
  const top=[...ents].filter(e=>typeof e.v==='number').sort((a,b)=>b.v-a.v)[0];
  const finding=top?`En yüksek: ${top.k} (${fmtVal(top.v,m)}).`:'';
  const scale=el('div',{class:'legend',style:'align-items:center'},el('span',{text:fmtCompact(mn,m)}),el('span',{style:'gap:1px'},ramp.map(h=>el('i',{style:`background:${h};width:18px;height:8px;border-radius:0`}))),el('span',{text:fmtCompact(mx,m)}));
  const rows=[...ents].sort((a,b)=>(b.v??-Infinity)-(a.v??-Infinity));
  const table={head:[s.x,cap(measureName(s))],rows:rows.slice(0,200).map(e=>[e.k,fmtVal(e.v,m)]),num:[1]};
  const caption=miss.length?`Haritada yeri bulunamayan ${miss.length} değer: ${miss.slice(0,4).join(', ')}${miss.length>4?' …':''}. Tablo görünümünde yer alır.`:null;
  const xl={kind:'bar',labels:rows.slice(0,40).map(e=>e.k),catName:s.x,fmt:excelFmtFor(m),series:[{name:cap(measureName(s)),values:rows.slice(0,40).map(e=>e.v)}]};
  return {title,finding,caption,table,xl,node:el('div',{style:'display:grid;gap:8px'},svg,scale)};
}

/* ---------- Ek formüller ---------- */
const trMonths=['Ocak','Şubat','Mart','Nisan','Mayıs','Haziran','Temmuz','Ağustos','Eylül','Ekim','Kasım','Aralık'];
const trDays=['Pazartesi','Salı','Çarşamba','Perşembe','Cuma','Cumartesi','Pazar'];
const chooseF=(idx,list)=>`CHOOSE(${idx},${list.map(x=>`"${x}"`).join(',')})`;
const trimS=v=>excelStr(v).replace(/ +/g,' ').trim();
function workDay(n,k){
  let d=Math.floor(n),c=Math.abs(k);const st=k<0?-1:1;
  while(c>0){d+=st;const w=serialToDate(d).getUTCDay();if(w!==0&&w!==6)c--}
  return d;
}
function quartileInc(nums,k){
  const s=nums.slice().sort((a,b)=>a-b),p=(s.length-1)*k/4,lo=Math.floor(p),hi=Math.ceil(p);
  return s[lo]+(s[hi]-s[lo])*(p-lo);
}
function parsePairs(rule){
  const parts=String(rule||'').split(';').map(x=>x.trim()).filter(Boolean).map(x=>{const i=x.indexOf(':');return i<0?null:[x.slice(0,i).trim(),x.slice(i+1).trim()]});
  if(!parts.length||parts.some(p=>!p)) throw new Error('Kural anlaşılamadı. Örnek: Ege:Batı;Marmara:Kuzey');
  return parts;
}
Object.assign(FX,{
  arith:{group:'Sayı',label:'İki sütun: topla, çıkar, çarp, böl',fields:[{k:'x',t:'col',label:'Birinci sütun'},{k:'op',t:'select',label:'İşlem',options:[['*','Çarp'],['+','Topla'],['-','Çıkar'],['/','Böl']]},{k:'y',t:'col',label:'İkinci sütun'}],
    build(p,w){const a=wsOf(w,p.x),b=wsOf(w,p.y),op=p.op||'*';return {header:`${p.x} ${op==='*'?'×':op==='/'?'÷':op} ${p.y}`,
      value:i=>{const x=toNum(cellVal(a,i)),y=toNum(cellVal(b,i));if(isErr(x))return x;if(isErr(y))return y;return op==='*'?x*y:op==='+'?add15(x,y):op==='-'?add15(x,-y):y===0?ERR.DIV:x/y},
      formula:r=>`${rowRef(w,a,r)}${op}${rowRef(w,b,r)}`}}},
  rowcalc:{group:'Sayı',label:'Satır hesabı: birden çok sütunu topla, ortala, en büyük, en küçük',fields:[{k:'fn',t:'select',label:'Hesap',options:[['SUM','Topla'],['AVERAGE','Ortalama'],['MAX','En büyük'],['MIN','En küçük']]},{k:'x',t:'col',label:'Birinci sütun'},{k:'y',t:'col',label:'İkinci sütun'},{k:'z',t:'colopt',label:'Üçüncü sütun'}],
    build(p,w){const fn=p.fn||'SUM',list=[p.x,p.y,p.z].filter(Boolean).map(n=>wsOf(w,n));return {header:tt(`Satır ${({SUM:'toplamı',AVERAGE:'ortalaması',MAX:'en büyüğü',MIN:'en küçüğü'})[fn]}`,`Row ${({SUM:'total',AVERAGE:'average',MAX:'max',MIN:'min'})[fn]}`),
      value:i=>{const vs=list.map(c=>cellVal(c,i)),e=vs.find(isErr);if(e)return e;const n=vs.filter(v=>typeof v==='number');
        if(fn==='SUM')return n.reduce((a,b)=>a+b,0);if(fn==='AVERAGE')return n.length?n.reduce((a,b)=>a+b,0)/n.length:ERR.DIV;if(!n.length)return 0;return fn==='MAX'?enBuyuk(n):enKucuk(n)},
      formula:r=>`${fn}(${list.map(c=>rowRef(w,c,r)).join(',')})`}}},
  sqrt:numOp('Sayı','KAREKÖK','karekök',x=>x<0?ERR.NUM:Math.sqrt(x),r=>`SQRT(${r})`),
  power:numOpN('Sayı','KUVVET','Üs',2,n=>`üssü ${n}`,(x,n)=>Math.pow(x,n),(r,n)=>`POWER(${r},${n})`),
  ceiling:numOpN('Sayı','TAVANAYUVARLA: katına yukarı yuvarla','Kat',10,'(tavan)',(x,n)=>n===0?0:Math.ceil(+(x/n).toFixed(9))*n,(r,n)=>`CEILING(${r},${n})`),
  floorm:numOpN('Sayı','TABANAYUVARLA: katına aşağı yuvarla','Kat',10,'(taban)',(x,n)=>n===0?ERR.DIV:Math.floor(+(x/n).toFixed(9))*n,(r,n)=>`FLOOR(${r},${n})`),
  find:{group:'Metin',label:'BUL: metnin kaçıncı karakterde olduğu',fields:[{k:'x',t:'col',label:'Sütun'},{k:'a',t:'text',label:'Aranan metin',def:' '}],
    build(p,w){const c=wsOf(w,p.x),a=String(p.a||' ');return {header:`${p.x} konum`,numFmt:'0',
      value:i=>{const v=cellVal(c,i);if(isErr(v))return v;const k=[...excelStr(v)].join('').indexOf(a);return k<0?ERR.VAL:k+1},
      formula:r=>`FIND(${quoteText(a)},${rowRef(w,c,r)})`}}},
  before:{group:'Metin',label:'İşaretten öncesini al',fields:[{k:'x',t:'col',label:'Sütun'},{k:'a',t:'text',label:'İşaret',def:'-'}],
    build(p,w){const c=wsOf(w,p.x),a=String(p.a||'-');return {header:`${p.x} öncesi`,
      value:i=>{const v=cellVal(c,i);if(isErr(v))return v;const s=excelStr(v),k=s.indexOf(a);return k<0?'':s.slice(0,k)},
      formula:r=>{const x=rowRef(w,c,r);return `IFERROR(LEFT(${x},FIND(${quoteText(a)},${x})-1),"")`}}}},
  after:{group:'Metin',label:'İşaretten sonrasını al',fields:[{k:'x',t:'col',label:'Sütun'},{k:'a',t:'text',label:'İşaret',def:'-'}],
    build(p,w){const c=wsOf(w,p.x),a=String(p.a||'-');return {header:`${p.x} sonrası`,
      value:i=>{const v=cellVal(c,i);if(isErr(v))return v;const s=excelStr(v),k=s.indexOf(a);return k<0?'':s.slice(k+a.length)},
      formula:r=>{const x=rowRef(w,c,r);return `IFERROR(MID(${x},FIND(${quoteText(a)},${x})+${a.length},LEN(${x})),"")`}}}},
  firstword:simple('Metin','İlk kelime','ilk kelime',v=>trimS(v).split(' ')[0],r=>`IFERROR(LEFT(TRIM(${r}),FIND(" ",TRIM(${r}))-1),TRIM(${r}))`),
  lastword:simple('Metin','Son kelime','son kelime',v=>{const a=trimS(v).split(' ');return a[a.length-1]},r=>`TRIM(RIGHT(SUBSTITUTE(TRIM(${r})," ",REPT(" ",255)),255))`),
  wordcount:simple('Metin','Kelime sayısı','kelime sayısı',v=>{const s=trimS(v);return s?s.split(' ').length:0},r=>`IF(TRIM(${r})="",0,LEN(TRIM(${r}))-LEN(SUBSTITUTE(TRIM(${r})," ",""))+1)`,num0),
  isblank:simple('Mantık','Boş mu','boş mu',v=>v===null||v===''?'Boş':'Dolu',r=>`IF(${r}="","Boş","Dolu")`),
  isnum:simple('Mantık','Sayı mı (ESAYIYSA)','sayı mı',v=>typeof v==='number'?'Sayı':'Değil',r=>`IF(ISNUMBER(${r}),"Sayı","Değil")`),
  betweenv:{group:'Mantık',label:'İki değer arasında mı',fields:[{k:'x',t:'col',label:'Sütun'},{k:'a',t:'text',label:'En az',def:'0'},{k:'b',t:'text',label:'En çok',def:'100'},{k:'yes',t:'text',label:'İçindeyse',def:'Evet'},{k:'no',t:'text',label:'Dışındaysa',def:'Hayır'}],
    build(p,w){const c=wsOf(w,p.x),a=lit(p.a),b=lit(p.b),y=lit(p.yes),n=lit(p.no);return {header:`${p.x} aralıkta mı`,
      value:i=>{const v=cellVal(c,i);if(isErr(v))return v;return compare(v,a.val)>=0&&compare(v,b.val)<=0?y.val:n.val},
      formula:r=>{const x=rowRef(w,c,r);return `IF(AND(${x}>=${a.text},${x}<=${b.text}),${y.text},${n.text})`}}}},
  mapvals:{group:'Mantık',label:'Değerleri eşle (iç içe EĞER)',help:'Örnek: Ege:Batı;Marmara:Kuzey. Listede olmayanlara Diğer yazılır.',fields:[{k:'x',t:'col',label:'Sütun'},{k:'rule',t:'text',label:'Kural',def:'A:Birinci;B:İkinci'},{k:'other',t:'text',label:'Diğerleri',def:'Diğer'}],
    build(p,w){const c=wsOf(w,p.x),pairs=parsePairs(p.rule),o=lit(p.other);return {header:`${p.x} eşlenmiş`,
      value:i=>{const v=cellVal(c,i);if(isErr(v))return v;const hit=pairs.find(([a])=>compare(v,lit(a).val)===0);return hit?lit(hit[1]).val:o.val},
      formula:r=>{let f=o.text;[...pairs].reverse().forEach(([a,b])=>{f=`IF(${rowRef(w,c,r)}=${lit(a).text},${lit(b).text},${f})`});return f}}}},
  monthname:{group:'Tarih',label:'Ay adı',fields:[{k:'x',t:'col',label:'Sütun'}],build:(p,w)=>oneCol(p,w,v=>{const n=toNum(v);return isErr(n)?n:trMonths[serialPart(n,'m')-1]},r=>chooseF(`MONTH(${r})`,trMonths),'ay adı')},
  dayname:{group:'Tarih',label:'Gün adı',fields:[{k:'x',t:'col',label:'Sütun'}],build:(p,w)=>oneCol(p,w,v=>{const n=toNum(v);return isErr(n)?n:trDays[(serialToDate(Math.floor(n)).getUTCDay()+6)%7]},r=>chooseF(`WEEKDAY(${r},2)`,trDays),'gün adı')},
  yearmonth:{group:'Tarih',label:'Yıl ve ay (2024-03)',fields:[{k:'x',t:'col',label:'Sütun'}],build:(p,w)=>oneCol(p,w,v=>{const n=toNum(v);return isErr(n)?n:`${serialPart(n,'y')}-${String(serialPart(n,'m')).padStart(2,'0')}`},r=>`YEAR(${r})&"-"&RIGHT("0"&MONTH(${r}),2)`,'yıl-ay')},
  workday:{group:'Tarih',label:'İŞGÜNÜ: iş günü ekle',fields:[{k:'x',t:'col',label:'Sütun'},{k:'n',t:'int',label:'Kaç iş günü',def:'5'}],
    build(p,w){const k=parseInt(p.n,10)||0;return oneCol(p,w,v=>{const n=toNum(v);return isErr(n)?n:workDay(n,k)},r=>`WORKDAY(${r},${k})`,`+${k} iş günü`,{numFmt:DATE_FMT})}},
  datebuild:{group:'Tarih',label:'TARİH: yıl, ay, gün sütunlarından tarih yap',fields:[{k:'x',t:'col',label:'Yıl'},{k:'y',t:'col',label:'Ay'},{k:'z',t:'col',label:'Gün'}],
    build(p,w){const a=wsOf(w,p.x),b=wsOf(w,p.y),c=wsOf(w,p.z);return {header:'Tarih',numFmt:DATE_FMT,
      value:i=>{const x=toNum(cellVal(a,i)),y=toNum(cellVal(b,i)),z=toNum(cellVal(c,i));if(isErr(x))return x;if(isErr(y))return y;if(isErr(z))return z;return dateToSerial(new Date(Date.UTC(x,y-1,z)))},
      formula:r=>`DATE(${rowRef(w,a,r)},${rowRef(w,b,r)},${rowRef(w,c,r)})`}}},
  age:{group:'Tarih',label:'Yaş veya kıdem (yıl)',fields:[{k:'x',t:'col',label:'Sütun'}],build:(p,w)=>oneCol(p,w,v=>{const n=toNum(v);if(isErr(n))return n;return dateDiff(n,Math.floor(Date.now()/864e5)+25569,'y')},r=>`DATEDIF(${r},TODAY(),"y")`,'yıl',num0)},
  fxrate:numOpN('Finans','Kurla çevir (kuru sen yazarsın)','Kur',32.5,'(çevrilmiş)',(x,n)=>x*n,(r,n)=>`${r}*${n}`),
  vatout:numOpN('Finans','KDV hariç tutar','KDV %',20,'KDV hariç',(x,n)=>x/(1+n/100),(r,n)=>`${r}/(1+${n}/100)`),
  vatadd:numOpN('Finans','KDV dahil tutar','KDV %',20,'KDV dahil',(x,n)=>x*(1+n/100),(r,n)=>`${r}*(1+${n}/100)`),
  pmt:{group:'Finans',label:'DEVRESEL_ÖDEME: aylık taksit',fields:[{k:'x',t:'col',label:'Anapara sütunu'},{k:'rate',t:'text',label:'Aylık faiz %',def:'3'},{k:'n',t:'int',label:'Kaç ay',def:'12'}],
    build(p,w){const c=wsOf(w,p.x),rl=numberLiteral(p.rate),n=Math.max(1,parseInt(p.n,10)||1);if(!rl)throw new Error('Faiz oranını sayı olarak yaz.');const r0=rl.val/100;
      return {header:`${p.x} taksit`,value:i=>{const v=toNum(cellVal(c,i));if(isErr(v))return v;return r0===0?v/n:v*r0/(1-Math.pow(1+r0,-n))},formula:r=>`PMT(${rl.text}/100,${n},-${rowRef(w,c,r)})`}}},
  modev:summaryDef('MODE','ENÇOK_OLAN','En çok tekrar eden'),
  varv:summaryDef('VAR','VAR: varyans','Varyans'),
  q1:summaryDef('QUARTILE1','DÖRTTEBİRLİK: birinci çeyrek','1. çeyrek'),
  q3:summaryDef('QUARTILE3','DÖRTTEBİRLİK: üçüncü çeyrek','3. çeyrek')
});
/* ---------- Ek araçlar ---------- */
TOOL_LIST.push(['Diğer araçlar',[['labels','QR ve barkod etiketleri'],['colors','Renge göre say ve topla']]]);
function qrSvg(text){
  const q=qrcode(0,'M');
  q.addData(unescape(encodeURIComponent(String(text))),'Byte');
  q.make();
  return q.createSvgTag({scalable:true,margin:2});
}
function barcodeNode(text){
  const svg=document.createElementNS('http://www.w3.org/2000/svg','svg');
  JsBarcode(svg,String(text),{format:'CODE128',height:44,width:1.5,fontSize:12,margin:4});
  return svg;
}
TOOL_VIEWS.labels=(body,w)=>{
  const p=TOOLS.p;p.kind=p.kind||'qr';
  const kindS=el('select',{onchange:e=>{p.kind=e.target.value;TOOLS.res=null;renderTools()}},[['qr','QR kod'],['code128','Barkod (Code 128)']].map(([v,t])=>el('option',{value:v,text:t})));kindS.value=p.kind;
  body.append(el('h3',{text:'QR ve barkod etiketleri'}),
    el('p',{class:'finding',text:'Seçtiğin sütundaki her değer için etiket oluşur. Yazdırabilir veya PDF olarak kaydedebilirsin. Excel dosyasına görsel yazılamadığı için çıktı bu sayfadır.'}),
    el('div',{class:'fxform'},colSelect(w,'Kodlanacak sütun',p.x,v=>{p.x=v;TOOLS.res=null;renderTools()}),colSelect(w,'Altına yazılacak sütun',p.y,v=>{p.y=v;TOOLS.res=null;renderTools()}),el('label',{class:'fxf'},el('span',{text:'Tür'}),kindS)),
    el('div',{class:'fxactions'},runBtn('Etiketleri oluştur',()=>{
      const c=wsOf(w,p.x)||w.cols[0],t=wsOf(w,p.y)||c;
      const grid=el('div',{class:'labels',id:'labelGrid'});
      let n=0,skipped=0,bad=0;
      for(let i=0;i<w.N;i++){
        const code=textOf(c,i);
        if(!code){skipped++;continue}
        if(n>=1000){skipped++;continue}
        const box=el('div',{class:'label'});
        try{
          if(p.kind==='qr'){const h=el('div',{class:'qr'});h.innerHTML=qrSvg(code);box.append(h)}
          else box.append(barcodeNode(code));
          box.append(el('div',{class:'lt',text:t===c&&p.kind!=='qr'?'':textOf(t,i)}));
          grid.append(box);n++;
        }catch(e){bad++}
      }
      TOOLS.res=el('div',{class:'toolres'},el('div',{class:'fxhead'},el('p',{class:'finding',text:`${fmtInt(n)} ${tt('etiket','labels')}.${skipped?tt(` ${fmtInt(skipped)} satır atlandı (boş veya ilk 1.000 dışında).`,` ${fmtInt(skipped)} rows skipped (empty or beyond the first 1,000).`):''}${bad?tt(` ${fmtInt(bad)} değer kodlanamadı.`,` ${fmtInt(bad)} values could not be encoded.`):''}`}),
        el('button',{class:'btn main',type:'button',text:'Yazdır veya PDF kaydet',onclick:()=>{document.documentElement.classList.add('printlabels');window.print();document.documentElement.classList.remove('printlabels')}})),grid);
    })));
};
TOOL_VIEWS.colors=(body)=>{
  body.append(el('h3',{text:'Renge göre say ve topla'}));
  const list=[];
  Object.values(MODEL.books||{}).forEach(b=>b.sheets.filter(s=>s.chosen).forEach(s=>list.push({b,s})));
  if(!list.length){body.append(el('p',{class:'finding',text:'Bu araç, seçili Excel sayfalarındaki hücre renklerine bakar. Yüklenmiş Excel sayfası yok.'}));return}
  const rows=[];
  list.forEach(({b,s})=>{
    const ws=b.wb.Sheets[s.name],m=new Map();
    Object.keys(ws).forEach(a=>{
      if(a[0]==='!') return;
      const c=ws[a],st=c.s;
      if(!st||st.patternType!=='solid'||!st.fgColor) return;
      const key=st.fgColor.rgb?'#'+String(st.fgColor.rgb).slice(-6).toUpperCase():`Tema ${st.fgColor.theme}`;
      const e=m.get(key)||{n:0,sum:0};
      e.n++;if(c.t==='n')e.sum+=c.v;m.set(key,e);
    });
    m.forEach((e,k)=>rows.push({file:b.file,sheet:s.name,key:k,n:e.n,sum:e.sum}));
  });
  if(!rows.length){body.append(el('p',{class:'finding',text:'Seçili sayfalarda dolgu rengi olan hücre bulunamadı.'}));return}
  const tb=el('table',{class:'t'},el('thead',null,el('tr',null,['Dosya','Sayfa','Renk','Hücre','Sayıların toplamı'].map((h,i)=>el('th',{class:i>2?'n':'',text:h})))),
    el('tbody',null,rows.map(r=>el('tr',null,el('td',{text:r.file}),el('td',{text:r.sheet}),el('td',null,r.key[0]==='#'?el('i',{class:'swatch',style:`background:${r.key}`}):null,r.key),el('td',{class:'n',text:fmtInt(r.n)}),el('td',{class:'n',text:nf2.format(r.sum)})))));
  body.append(el('div',{class:'tw'},tb),el('div',{class:'fxactions'},el('button',{class:'btn main',type:'button',text:"Excel'e aktar",onclick:()=>downloadBook(tt('Renge gore','By colour'),[{name:tt('Renkler','Colours'),aoa:[LANG==='en'?['File','Sheet','Colour','Cells','Sum of numbers']:['Dosya','Sayfa','Renk','Hücre','Sayıların toplamı'],...rows.map(r=>[r.file,r.sheet,r.key,r.n,r.sum])],widths:[24,16,12,8,16]}])})));
};
