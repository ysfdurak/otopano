'use strict';
/* Etkileşimler: hangi grafikte ipucu, detay ve yer imi olacağı; dilimleyici ve KPI seçimi; detay sayfası */
const TIP_MODES=[['rich','Ayrıntılı'],['simple','Basit'],['off','Kapalı']];
const DRILLABLE=new Set(['bar','share','line','heat','hist','scatter','map','k2']);
function defaultIx(){return {asked:false,show:false,bmBar:true,bmScope:{filters:true,charts:true,slicers:true},slicers:[],kpis:null}}
const ixKey=()=>STATE.key+':ix';
function ixLoad(){
  STATE.ix=defaultIx();
  try{
    const v=JSON.parse(store(ixKey())||'null');
    if(v&&typeof v==='object') Object.assign(STATE.ix,v,{show:false});
  }catch(e){}
  if(MODEL.ixAsked) STATE.ix.asked=true;
  if(!Array.isArray(STATE.ix.slicers)) STATE.ix.slicers=[];
  if(!STATE.ix.bmScope||typeof STATE.ix.bmScope!=='object') STATE.ix.bmScope=defaultIx().bmScope;
}
function ixSave(){const {show,...rest}=STATE.ix;store(ixKey(),JSON.stringify(rest))}
const ixOf=s=>({tip:(s.ix&&s.ix.tip)||'rich',drill:DRILLABLE.has(s.type)&&!(s.ix&&s.ix.drill===false),bm:!(s.ix&&s.ix.bm===false),cols:(s.ix&&s.ix.cols)||null});
function ixSet(s,patch){s.ix={...(s.ix||{}),...patch};markCustom()}

/* ---------- İpucu seçimi ---------- */
function chartTip(s,fn){
  const t=s&&s.id!==undefined?ixOf(s).tip:'rich';
  if(t==='off') return {enabled:false};
  if(t==='simple') return richTooltip(ctx=>{
    const m=fn(ctx);if(!m) return m;
    return {title:m.title,main:m.main,mainLabel:m.mainLabel,rows:m.main?[]:m.rows};
  });
  return richTooltip(fn);
}
function drawTipModel(m,x,y){
  const box=tipEl();box.textContent='';
  fillTip(box,m);
  box.hidden=false;
  const w=box.offsetWidth,h=box.offsetHeight;
  let px=x+14;if(px+w>innerWidth-8) px=x-w-14;if(px<8) px=8;
  box.style.left=px+'px';box.style.top=Math.max(8,Math.min(y-h/2,innerHeight-h-8))+'px';
}
/* Isı tablosu ve pay şeridi gibi kanvas dışı öğeler için */
function htmlTip(s,node,fn){
  const mode=ixOf(s).tip;
  if(mode==='off') return node;
  const show=e=>{
    let m=fn();if(!m) return;
    if(mode==='simple') m={title:m.title,main:m.main,mainLabel:m.mainLabel};
    drawTipModel(m,e.clientX,e.clientY);
  };
  node.addEventListener('mouseenter',show);
  node.addEventListener('mousemove',e=>{if(!tipEl().hidden)drawTipModel(fn(),e.clientX,e.clientY)});
  node.addEventListener('mouseleave',()=>{tipEl().hidden=true});
  return node;
}

/* ---------- Tıklama menüsü ---------- */
function closeMenu(){const m=$('chartMenu');if(m){m.hidden=true;m.textContent=''}}
function showMenu(x,y,title,items){
  const m=$('chartMenu');m.textContent='';
  m.append(el('div',{class:'mt',text:title}));
  items.forEach(([label,fn])=>m.append(el('button',{class:'btn',type:'button',text:label,onclick:()=>{closeMenu();fn()}})));
  m.hidden=false;
  const w=m.offsetWidth,h=m.offsetHeight;
  m.style.left=Math.max(8,Math.min(x,innerWidth-w-8))+'px';
  m.style.top=Math.max(8,Math.min(y,innerHeight-h-8))+'px';
  const first=m.querySelector('button');if(first) first.focus();
}
document.addEventListener('mousedown',e=>{const m=$('chartMenu');if(m&&!m.hidden&&!m.contains(e.target))closeMenu()});
document.addEventListener('keydown',e=>{if(e.key==='Escape')closeMenu()});
/* Grafik öğesine tıklanınca: detay açıksa sor, kapalıysa filtrele */
function onPick(s,evt,label,filterFn,drillFn){
  tipEl().hidden=true;
  const drill=ixOf(s).drill&&drillFn;
  if(drill&&filterFn) showMenu(evt.x,evt.y,label,[['Bununla filtrele',filterFn],['Detaya git',drillFn]]);
  else if(drill) drillFn();
  else if(filterFn) filterFn();
}
const clickXY=(e)=>{const n=e.native||e;return {x:n.clientX,y:n.clientY}};

/* ---------- Detay sayfası ---------- */
const DRILL={on:false,spec:null,label:'',idx:[],cols:null,sortCol:null,sortDir:1,page:0,back:null};
const DRILL_PAGE=100;
function drillRows(s,label,pred,baseMask){
  const m=baseMask||applyWhere(s,computeMask(null));
  const idx=[];
  for(let i=0;i<STATE.N;i++) if(m[i]&&pred(i)) idx.push(i);
  Object.assign(DRILL,{on:true,spec:s,label,idx,cols:ixOf(s).cols,sortCol:null,sortDir:1,page:0,back:window.scrollY});
  renderDrill();
}
function drillCols(){
  const all=STATE.columns.filter(c=>c.type!=='ignore');
  if(!DRILL.cols) return all;
  const out=all.filter(c=>DRILL.cols.includes(c.name));
  return out.length?out:all;
}
function drillVisible(on){
  ['kpis','sheet','askBar','ixBar','bmBar','slicers','topbar','modes'].forEach(id=>{const e=$(id);if(e) e.style.display=on?'none':''});
  $('drillPanel').hidden=!on;
}
function closeDrill(){
  if(!DRILL.on) return;
  DRILL.on=false;
  drillVisible(false);
  if(DRILL.back!==null) window.scrollTo(0,DRILL.back);
}
function cellText(c,v){
  if(v===null||v===undefined) return '';
  if(c.type==='date') return fmtDate(v);
  if(c.type==='number') return fmtVal(v,c);
  return String(v);
}
function renderDrill(){
  drillVisible(true);
  const box=$('drillPanel');box.textContent='';
  const s=DRILL.spec,cols=drillCols();
  const n=DRILL.idx.length;
  const fparts=[];
  Object.entries(STATE.filters).forEach(([k,v])=>{if(v.size)fparts.push(`${k}: ${[...v].join(', ')}`)});
  if(STATE.datePreset!=='all') fparts.push(tt(`Tarih: ${STATE.dateFrom?fmtDate(STATE.dateFrom):'başlangıç'} – ${STATE.dateTo?fmtDate(STATE.dateTo):'son'}`,`Date: ${STATE.dateFrom?fmtDate(STATE.dateFrom):'start'} – ${STATE.dateTo?fmtDate(STATE.dateTo):'end'}`));
  if(s.where) fparts.push(whereLabel(s.where));
  box.append(el('div',{class:'fxhead'},
    el('div',null,el('h2',{text:`Detay: ${DRILL.label}`}),el('p',{class:'finding',text:tt(`${fmtInt(n)} satır.${fparts.length?' Filtre: '+fparts.join('; ')+'.':''}`,`${fmtInt(n)} rows.${fparts.length?' Filter: '+fparts.join('; ')+'.':''}`)})),
    el('div',{class:'fxtools'},
      el('button',{class:'btn line',type:'button',text:'Panoya dön',onclick:closeDrill}),
      el('button',{class:'btn main',type:'button',text:"Excel'e aktar",onclick:()=>downloadDrill(cols)}))));
  /* Özet */
  const mask=new Uint8Array(STATE.N);DRILL.idx.forEach(i=>{mask[i]=1});
  const M=rankColumns().measures.slice(0,4);
  if(M.length) box.append(el('div',{class:'dsum'},M.map(c=>el('div',null,el('span',{text:`${AGG_LABEL[c.agg]} ${c.name}`}),el('b',{text:fmtVal(overall(mask,c,c.agg),c)})))));
  /* Sütun seçimi */
  const chosen=new Set(cols.map(c=>c.name));
  box.append(el('details',{class:'tipfields'},el('summary',{text:`Sütunlar (${cols.length}/${STATE.columns.length})`}),
    el('div',{class:'fxchecks'},STATE.columns.map(c=>{
      const i=el('input',{type:'checkbox',onchange:e=>{
        e.target.checked?chosen.add(c.name):chosen.delete(c.name);
        if(!chosen.size) chosen.add(c.name);
        DRILL.cols=chosen.size===STATE.columns.length?null:[...chosen];
        ixSet(s,{cols:DRILL.cols});
        renderDrill();
        const d=$('drillPanel').querySelector('details');if(d) d.open=true;
      }});i.checked=chosen.has(c.name);
      return el('label',{class:'toggle'},i,el('span',{text:c.name}));
    }))));
  /* Sıralama */
  let idx=DRILL.idx;
  if(DRILL.sortCol){
    const c=STATE.byName.get(DRILL.sortCol);
    if(c){
      const d=DRILL.sortDir;
      idx=idx.slice().sort((a,b)=>{
        const x=c.values[a],y=c.values[b];
        if(x===null||x===undefined) return y===null||y===undefined?0:1;
        if(y===null||y===undefined) return -1;
        return (typeof x==='number'&&typeof y==='number'?x-y:String(x).localeCompare(String(y),'tr'))*d;
      });
    }
  }
  const pages=Math.max(1,Math.ceil(n/DRILL_PAGE));
  if(DRILL.page>=pages) DRILL.page=pages-1;
  const from=DRILL.page*DRILL_PAGE,slice=idx.slice(from,from+DRILL_PAGE);
  const tbl=el('table',{class:'t'},
    el('thead',null,el('tr',null,cols.map(c=>{
      const on=DRILL.sortCol===c.name;
      return el('th',{class:c.type==='number'?'n':'','aria-sort':on?(DRILL.sortDir>0?'ascending':'descending'):'none'},
        el('button',{class:'thb',type:'button',text:c.name+(on?(DRILL.sortDir>0?' ▲':' ▼'):''),onclick:()=>{
          if(on) DRILL.sortDir=-DRILL.sortDir;else{DRILL.sortCol=c.name;DRILL.sortDir=1}
          DRILL.page=0;renderDrill();
        }}));
    }))),
    el('tbody',null,slice.map(i=>el('tr',null,cols.map(c=>el('td',{class:c.type==='number'?'n':'',text:cellText(c,c.values[i])}))))));
  box.append(el('div',{class:'tw drillt'},tbl));
  if(!n) box.append(el('p',{class:'finding',text:'Bu seçimde satır yok.'}));
  if(pages>1) box.append(el('div',{class:'fxactions'},
    el('button',{class:'btn line',type:'button',text:'Önceki',disabled:DRILL.page===0,onclick:()=>{DRILL.page--;renderDrill()}}),
    el('span',{class:'finding',text:`${fmtInt(from+1)}–${fmtInt(Math.min(n,from+DRILL_PAGE))} / ${fmtInt(n)}`}),
    el('button',{class:'btn line',type:'button',text:'Sonraki',disabled:DRILL.page>=pages-1,onclick:()=>{DRILL.page++;renderDrill()}})));
  window.scrollTo(0,0);
}
function downloadBook(name,sheets){
  const wb=XLSX.utils.book_new(),used=new Set();
  sheets.forEach(({name:sn,aoa,widths})=>{
    const ws=XLSX.utils.aoa_to_sheet(aoa);
    if(widths) ws['!cols']=widths.map(w=>({wch:w}));
    let nm=safeSheet(sn),i=1;
    while(used.has(nm.toLocaleLowerCase('tr'))){i++;nm=safeSheet(`${String(sn).slice(0,26)} ${i}`)}
    used.add(nm.toLocaleLowerCase('tr'));
    XLSX.utils.book_append_sheet(wb,ws,nm);
  });
  const buf=XLSX.write(wb,{bookType:'xlsx',type:'array',compression:true});
  const url=URL.createObjectURL(new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
  const a=el('a',{download:safeName(name)+'.xlsx',href:url});
  document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),2000);
}
/* Hücre değerleri tarih ve sayı olarak yazılır */
function xlCell(c,v){
  if(v===null||v===undefined) return null;
  if(c.type==='date'&&typeof v==='number') return {t:'n',v:v/864e5+25569,z:xlDate()};
  return v;
}
function downloadDrill(cols){
  const aoa=[cols.map(c=>c.name)];
  DRILL.idx.forEach(i=>aoa.push(cols.map(c=>xlCell(c,c.values[i]))));
  downloadBook(`${tt('Detay','Detail')} ${trS(DRILL.label)}`,[{name:tt('Detay','Detail'),aoa,widths:cols.map(c=>Math.min(30,c.name.length+6))}]);
}

/* ---------- Dilimleyiciler ---------- */
function renderSlicers(){
  const box=$('slicers');if(!box) return;
  box.textContent='';
  const names=(STATE.ix.slicers||[]).filter(n=>{const c=STATE.byName.get(n);return c&&isDim(c)});
  box.hidden=!names.length;
  names.forEach(n=>{
    const c=STATE.byName.get(n);
    const here=groupBy(computeMask(n),c.values,null,'count');
    const keys=[...(c.counts?c.counts.keys():here.keys())];
    if(c.ordered){const sf=c.sortOrder||(x=>parseFloat(x));keys.sort((a,b)=>sf(a)-sf(b))}
    const sel=STATE.filters[n];
    box.append(el('div',{class:'slicer'},
      el('div',{class:'slh'},el('b',{text:n}),sel&&sel.size?el('button',{class:'btn',type:'button',text:'Temizle','aria-label':`${n} seçimini temizle`,onclick:()=>{delete STATE.filters[n];renderAll()}}):null),
      el('div',{class:'slv',role:'group','aria-label':n},keys.map(k=>{
        const on=!!(sel&&sel.has(k)),has=here.has(k);
        return el('button',{class:'chip'+(on?' on':'')+(has?'':' none'),type:'button','aria-pressed':String(on),text:k,onclick:()=>toggleFilter(n,k)});
      }))));
  });
}
function renderBmBar(){
  const box=$('bmBar');if(!box) return;
  box.textContent='';
  const marks=STATE.ix.bmBar?bmList():[];
  box.hidden=!marks.length;
  if(!marks.length) return;
  box.append(el('span',{class:'finding',text:'Görünümler:'}));
  marks.forEach(b=>box.append(el('button',{class:'chip'+(BM_ACTIVE===b.name?' on':''),type:'button','aria-pressed':String(BM_ACTIVE===b.name),text:b.name,onclick:()=>applyBookmark(b)})));
}

/* ---------- Etkileşim paneli ---------- */
function specLabel(s,mask){
  try{return buildChart(s,mask,'lbl'+s.id).title}catch(e){return specTitle(s)}
}
function rerenderIx(){STATE.ix.show=true;ixSave();renderAll()}
function applyToAll(patchFn){
  STATE.specs.forEach(s=>{const p=patchFn(s);if(p) s.ix={...(s.ix||{}),...p}});
  markCustom();
}
let IX_ASK_OPEN=false;
function askCard(){
  if(!IX_ASK_OPEN&&location.hash!=='#tumformuller') return el('div',{class:'ixnote'},
    el('span',{text:'Bilgi kutusu ve detaya gitme bütün grafiklerde açık.'}),
    el('button',{class:'btn line',type:'button',text:'Nerede olsun, seçeyim',onclick:()=>{IX_ASK_OPEN=true;renderAll()}}),
    el('button',{class:'btn',type:'button',text:'Tamam',onclick:()=>{STATE.ix.asked=true;MODEL.ixAsked=true;try{localStorage.setItem('otopano.ixSeen','1')}catch(e){}ixSave();renderAll()}}));
  const q=(label,opts,def)=>{
    const sel=el('select',null,opts.map(([v,t])=>el('option',{value:v,text:t})));sel.value=def;
    return {sel,node:el('label',{class:'fxf'},el('span',{text:label}),sel)};
  };
  const a=q('Tooltip nerede olsun?',[['rich','Tüm grafiklerde, ayrıntılı'],['simple','Tüm grafiklerde, yalnız değer'],['off','Hiçbirinde'],['pick','Grafik grafik seçeceğim']],'rich');
  const b=q('Drillthrough nerede olsun?',[['on','Tüm grafiklerde'],['off','Hiçbirinde'],['pick','Grafik grafik seçeceğim']],'on');
  const c=q('Yer imleri nerede olsun?',[['bar','Panonun üstünde düğme olarak'],['menu','Yalnız Yer imleri menüsünde']],'bar');
  return el('div',{class:'ixask'},
    el('h3',{text:'Bu panoda etkileşimler nerede olsun?'}),
    el('div',{class:'fxform'},a.node,b.node,c.node),
    el('div',{class:'fxactions'},
      el('button',{class:'btn main',type:'button',text:'Uygula',onclick:()=>{
        const pick=a.sel.value==='pick'||b.sel.value==='pick';
        if(a.sel.value!=='pick'||b.sel.value!=='pick') applyToAll(()=>{
          const p={};
          if(a.sel.value!=='pick') p.tip=a.sel.value;
          if(b.sel.value!=='pick') p.drill=b.sel.value==='on';
          return p;
        });
        STATE.ix.bmBar=c.sel.value==='bar';
        STATE.ix.asked=true;
        MODEL.ixAsked=true;
        STATE.ix.show=pick;
        ixSave();renderAll();
      }}),
      el('button',{class:'btn',type:'button',text:'Şimdilik geç',onclick:()=>{STATE.ix.asked=true;MODEL.ixAsked=true;ixSave();renderAll()}})));
}
function checksFor(items,chosen,onChange,summaryText){
  return el('details',{class:'tipfields'},el('summary',{text:summaryText}),
    el('div',{class:'fxchecks'},items.map(n=>{
      const i=el('input',{type:'checkbox',onchange:e=>{e.target.checked?chosen.add(n):chosen.delete(n);onChange(chosen)}});i.checked=chosen.has(n);
      return el('label',{class:'toggle'},i,el('span',{text:n}));
    })));
}
function renderIxBar(mask){
  const box=$('ixBar');if(!box) return;
  box.textContent='';
  const ix=STATE.ix;
  /* Bir kez Tamam denince bu tarayıcıda başka dosyalarda da sorulmaz */
  let seen=false;try{seen=localStorage.getItem('otopano.ixSeen')==='1'}catch(e){}
  const asking=!ix.asked&&!seen;
  box.hidden=!(asking||ix.show);
  if(box.hidden) return;
  if(asking){box.append(askCard());return}
  const allCols=STATE.columns.map(c=>c.name),nums=STATE.columns.filter(c=>c.type==='number').map(c=>c.name);
  box.append(el('div',{class:'fxhead'},el('h3',{text:'Etkileşimler'}),
    el('button',{class:'btn',type:'button',text:'Kapat',onclick:()=>{ix.show=false;renderAll()}})));
  const bulk=(label,opts,fn)=>{
    const sel=el('select',{'aria-label':label,onchange:e=>{if(!e.target.value)return;fn(e.target.value);rerenderIx()}},[['',label],...opts].map(([v,t])=>el('option',{value:v,text:t})));
    return sel;
  };
  box.append(el('div',{class:'ixbulk'},el('span',{class:'finding',text:'Hepsine uygula:'}),
    bulk('Tooltip',TIP_MODES,v=>applyToAll(()=>({tip:v}))),
    bulk('Drillthrough',[['on','Açık'],['off','Kapalı']],v=>applyToAll(()=>({drill:v==='on'}))),
    bulk('Yer imine dahil',[['on','Evet'],['off','Hayır']],v=>applyToAll(()=>({bm:v==='on'})))));
  const rows=STATE.specs.map(s=>{
    const o=ixOf(s);
    const tipSel=el('select',{'aria-label':'Tooltip',onchange:e=>{ixSet(s,{tip:e.target.value});rerenderIx()}},TIP_MODES.map(([v,t])=>el('option',{value:v,text:t})));tipSel.value=o.tip;
    const dr=el('input',{type:'checkbox','aria-label':'Drillthrough',onchange:e=>{ixSet(s,{drill:e.target.checked});rerenderIx()}});dr.checked=o.drill;
    const bm=el('input',{type:'checkbox','aria-label':'Yer imine dahil',onchange:e=>{ixSet(s,{bm:e.target.checked});rerenderIx()}});bm.checked=o.bm;
    const shown=el('input',{type:'checkbox','aria-label':'Panoda göster',onchange:e=>{s.hidden=!e.target.checked;markCustom();rerenderIx()}});shown.checked=!s.hidden;
    const tipChosen=new Set(s.tip||[]);
    const colChosen=new Set(o.cols||allCols);
    return el('tr',{class:s.hidden?'off':''},
      el('td',null,shown),
      el('td',{text:specLabel(s,mask)}),
      el('td',null,tipSel,o.tip==='rich'&&['bar','line'].includes(s.type)&&nums.length?checksFor(nums,tipChosen,ch=>{s.tip=[...ch];markCustom();rerenderIx()},tipChosen.size?`Alanlar (${tipChosen.size})`:'Alanlar: otomatik'):null),
      el('td',null,dr,o.drill?checksFor(allCols,colChosen,ch=>{ixSet(s,{cols:ch.size===allCols.length||!ch.size?null:[...ch]});rerenderIx()},o.cols?`Detay sütunları (${o.cols.length})`:'Detay: tüm sütunlar'):null),
      el('td',null,bm));
  });
  box.append(el('div',{class:'tw ixt'},el('table',{class:'t'},
    el('thead',null,el('tr',null,['Panoda','Grafik','Tooltip','Drillthrough','Yer imi'].map(h=>el('th',{text:h})))),
    el('tbody',null,rows))));
  box.append(el('p',{class:'finding',text:'Drillthrough açıkken grafikteki bir değere tıklayınca filtreleme veya detaya gitme sorulur. Kapalıysa tıklama yalnız filtreler. Yer imi kapalı grafik, görünüm açılınca değişmeden kalır.'}));
  /* Dilimleyici, KPI, yer imi */
  const dims=STATE.columns.filter(isDim).map(c=>c.name);
  const slSet=new Set(ix.slicers);
  const kpiAll=[...nums,'Kayıt sayısı'];
  const kpiSet=new Set(ix.kpis||[...rankColumns().measures.slice(0,3).map(c=>c.name),'Kayıt sayısı']);
  const scope=(k,label)=>{const i=el('input',{type:'checkbox',onchange:e=>{ix.bmScope[k]=e.target.checked;rerenderIx()}});i.checked=ix.bmScope[k]!==false;return el('label',{class:'toggle'},i,el('span',{text:label}))};
  const bar=el('input',{type:'checkbox',onchange:e=>{ix.bmBar=e.target.checked;rerenderIx()}});bar.checked=!!ix.bmBar;
  box.append(el('div',{class:'ixgrid'},
    el('div',null,el('h4',{text:'Dilimleyiciler'}),dims.length?el('div',{class:'fxchecks'},dims.map(n=>{
      const i=el('input',{type:'checkbox',onchange:e=>{e.target.checked?slSet.add(n):slSet.delete(n);ix.slicers=[...slSet];rerenderIx()}});i.checked=slSet.has(n);
      return el('label',{class:'toggle'},i,el('span',{text:n}));
    })):el('p',{class:'finding',text:'Kategori sütunu yok.'})),
    el('div',null,el('h4',{text:'KPI kartları'}),el('div',{class:'fxchecks'},kpiAll.map(n=>{
      const i=el('input',{type:'checkbox',onchange:e=>{e.target.checked?kpiSet.add(n):kpiSet.delete(n);ix.kpis=[...kpiSet];rerenderIx()}});i.checked=kpiSet.has(n);
      return el('label',{class:'toggle'},i,el('span',{text:n}));
    }))),
    el('div',null,el('h4',{text:'Yer imleri'}),
      el('label',{class:'toggle'},bar,el('span',{text:'Panonun üstünde düğme göster'})),
      el('p',{class:'finding',text:'Yer imi neyi hatırlasın:'}),scope('filters','Filtreler'),scope('charts','Grafikler ve ayarları'),scope('slicers','Dilimleyici seçimi'),
      el('p',{class:'finding',text:'Yer imi eklemek, güncellemek ve silmek için üstteki Yer imleri menüsünü kullan.'}))));
}
