'use strict';
/* Analiz: geçen yılı enflasyonla genişletip bu yılla kıyaslar, ciroya oranlar, bütçeyle karşılaştırır. */
const PERF={cfg:null,view:'month',dim:'',open:true,note:null};
const PERF_KEY='otopano.analiz';
const INF_KINDS=[['index','Endeks (ör. TÜFE 2003=100)'],['yoy','Yıllık % değişim'],['mom','Aylık % değişim'],['fixed','Tek oran yazacağım']];
const SRC_DEFS={
  actual:{label:'Bu yılın gerçekleşeni (maliyet)',req:true,dim:true},
  prior:{label:'Geçen yıl gerçekleşeni',hint:'Boş bırakırsan aynı tablodan alınır.',dim:true},
  inflation:{label:'Enflasyon'},
  revenue:{label:'Ciro'},
  budget:{label:'Bütçe gideri',dim:true},
  budgetRev:{label:'Bütçe cirosu'}
};
const groupSig=g=>{const t=MODEL.tables.find(x=>x.group===g);return t?t.sig:''};
const srcMonthOf=v=>{
  if(typeof v==='number') return v>=1&&v<=12&&Math.floor(v)===v?v:null;
  if(v===null||v===undefined) return null;
  const s=fold(String(v).trim());
  if(/^\d{1,2}$/.test(s)){const n=+s;return n>=1&&n<=12?n:null}
  const k=MONTH_LOOKUP.get(s);
  return k===undefined?null:k+1;
};
function perfGuessTable(words,skip){
  const gs=groupsOn().filter(g=>!(skip||[]).includes(g));
  const score=g=>{const w=getWS(g),t=tokens(w.label+' '+w.cols.map(c=>c.name).join(' '));return t.reduce((a,x)=>a+(words.some(p=>x.startsWith(p))?1:0),0)};
  const best=gs.map(g=>[g,score(g)]).sort((a,b)=>b[1]-a[1])[0];
  return best&&best[1]>0?best[0]:null;
}
const dateColsOf=w=>w.cols.filter(c=>c.type==='date');
const numColsOf=w=>w.cols.filter(c=>c.type==='number'||c.calcNum);
function pickVal(w,words){
  const ns=numColsOf(w);
  return (ns.find(c=>tokens(c.name).some(t=>words.some(p=>t.startsWith(p))))||ns[0]||{}).name||null;
}
function newSource(g,words){
  if(!g) return {g:null};
  const w=getWS(g),d=dateColsOf(w)[0];
  return {g,date:d?d.name:null,year:null,month:null,val:pickVal(w,words),fCol:null,fVals:[],dim:null};
}
function perfDefaults(){
  const act=MODEL.active;
  const inf=perfGuessTable(['enflasyon','tufe','ufe','cpi','endeks','inflation'],[act]);
  const rev=perfGuessTable(['ciro','gelir','hasilat','revenue','satis'],[act,inf]);
  const bud=perfGuessTable(['butce','budget','plan'],[act,inf,rev]);
  const iw=inf?getWS(inf):null;
  const iNames=iw?iw.cols.map(c=>fold(c.name)).join(' '):'';
  const cfg={
    year:null,
    actual:newSource(act,['opex','gider','maliyet','tutar','harcama','cost']),
    prior:{g:null},
    inflation:inf?{...newSource(inf,['tufe','enflasyon','endeks','oran','deger','cpi']),kind:/endeks|index/.test(iNames)?'index':/aylik|monthly/.test(iNames)?'mom':'yoy',scale:'auto',fixed:'50'}:{g:null,kind:'fixed',scale:'auto',fixed:'50'},
    revenue:newSource(rev,['ciro','gelir','hasilat','satis','revenue','tutar']),
    budget:newSource(bud,['opex','gider','maliyet','butce','tutar','budget']),
    budgetRev:{g:null}
  };
  /* Bütçe tablosunda ciro sütunu da varsa önerilir */
  if(bud){
    const c=numColsOf(getWS(bud)).find(x=>tokens(x.name).some(t=>['ciro','gelir','hasilat','revenue','satis'].some(p=>t.startsWith(p))));
    if(c&&c.name!==cfg.budget.val) cfg.budgetRev={...newSource(bud,[]),val:c.name};
    const o=numColsOf(getWS(bud)).find(x=>x.name!==(c&&c.name));
    if(c&&cfg.budget.val===c.name&&o) cfg.budget.val=o.name;
  }
  return cfg;
}
function perfSave(){
  const c=PERF.cfg;if(!c) return;
  const ref={};
  Object.keys(SRC_DEFS).forEach(k=>{if(c[k]&&c[k].g)ref[k]=groupSig(c[k].g)});
  store(PERF_KEY+':'+groupSig(c.actual.g),JSON.stringify({cfg:c,ref}));
}
function perfLoad(){
  if(PERF.cfg&&groupsOn().includes(PERF.cfg.actual.g)&&Object.keys(SRC_DEFS).every(k=>!PERF.cfg[k]||!PERF.cfg[k].g||groupsOn().includes(PERF.cfg[k].g))) return;
  PERF.cfg=perfDefaults();
  try{
    const raw=store(PERF_KEY+':'+groupSig(MODEL.active));
    if(!raw) return;
    const {cfg,ref}=JSON.parse(raw);
    /* Aynı biçimli dosyalar yeniden yüklendiyse kaydedilmiş ayarlar tablolara eşlenir */
    const find=sig=>groupsOn().find(g=>groupSig(g)===sig)||null;
    Object.keys(SRC_DEFS).forEach(k=>{
      if(!cfg[k]) return;
      if(ref[k]){const g=find(ref[k]);if(g) cfg[k].g=g;else cfg[k]=k==='inflation'?{...cfg[k],g:null}:{g:null}}
      else cfg[k].g=null;
    });
    cfg.actual.g=MODEL.active;
    cfg.year=null;
    PERF.cfg=cfg;
  }catch(e){console.error(e)}
}
/* Satırı yıl ve aya çevirir */
function srcPeriodFn(w,s){
  if(s.date){
    const c=wsOf(w,s.date);
    if(!c) return null;
    return i=>{const v=c.values[i];if(typeof v!=='number')return null;const d=new Date(v);return [d.getUTCFullYear(),d.getUTCMonth()+1]};
  }
  const y=s.year?wsOf(w,s.year):null,m=s.month?wsOf(w,s.month):null;
  if(!y||!m) return null;
  return i=>{const yy=Number(y.values[i]),mm=srcMonthOf(m.values[i]);return Number.isFinite(yy)&&yy>1900&&mm?[yy,mm]:null};
}
function srcFilterFn(w,s){
  if(!s.fCol||!s.fVals||!s.fVals.length) return ()=>true;
  const c=wsOf(w,s.fCol);if(!c) return ()=>true;
  const set=new Set(s.fVals);
  return i=>set.has(textOf(c,i));
}
/* {yıl:{ay:{sum,n}}} */
function srcMonthly(s,dimVal){
  const out=new Map();
  if(!s||!s.g||!groupsOn().includes(s.g)) return out;
  const w=getWS(s.g),per=srcPeriodFn(w,s),vc=s.val?wsOf(w,s.val):null;
  if(!per||!vc) return out;
  const flt=srcFilterFn(w,s),dc=s.dim?wsOf(w,s.dim):null;
  for(let i=0;i<w.N;i++){
    if(!flt(i)) continue;
    if(dimVal&&dc&&textOf(dc,i)!==dimVal) continue;
    const p=per(i);if(!p) continue;
    const v=cellVal(vc,i);
    if(typeof v!=='number') continue;
    const k=p[0]*100+p[1];
    const e=out.get(k)||{sum:0,n:0};
    e.sum+=v;e.n++;out.set(k,e);
  }
  return out;
}
const getM=(map,y,m)=>{const e=map.get(y*100+m);return e&&e.n?e.sum:null};
/* Enflasyon çarpanı: bu yılın ayı için, geçen yılın aynı ayından bugüne */
function inflationFactors(cfg,Y,warns){
  const inf=cfg.inflation,F=new Array(13).fill(null);
  if(inf.kind==='fixed'){
    const l=numberLiteral(inf.fixed);
    if(!l){warns.push('Enflasyon oranını sayı olarak yaz.');return F}
    for(let m=1;m<=12;m++) F[m]=1+l.val/100;
    return F;
  }
  const map=srcMonthly(inf,'');
  if(!map.size) {if(inf.g)warns.push('Enflasyon tablosundan değer okunamadı.');return F}
  let dup=0;map.forEach(e=>{if(e.n>1)dup++});
  if(dup) warns.push(`Enflasyon tablosunda ${dup} ayda birden çok satır var, ortalamaları alındı. Tek bir seri için filtre kullan.`);
  const val=(y,m)=>{const e=map.get(y*100+m);return e?e.sum/e.n:null};
  let div=100;
  if(inf.scale==='ratio') div=1;
  else if(inf.scale==='auto'&&inf.kind!=='index'){
    const abs=[...map.values()].map(e=>Math.abs(e.sum/e.n)).sort((a,b)=>a-b),med=abs[abs.length>>1];
    if(med<(inf.kind==='mom'?.2:1.5)){div=1;warns.push('Enflasyon değerleri oran olarak yorumlandı (0,65 = %65). Yanlışsa Değerlerin biçimi alanını değiştir.')}
  }
  const missing=[];
  for(let m=1;m<=12;m++){
    if(inf.kind==='index'){const a=val(Y,m),b=val(Y-1,m);if(a!==null&&b!==null&&b!==0)F[m]=a/b}
    else if(inf.kind==='yoy'){const a=val(Y,m);if(a!==null)F[m]=1+a/div}
    else{
      let f=1,ok=true;
      for(let k=1;k<=12;k++){
        const mm=m+k,yy=mm>12?Y:Y-1,mn=mm>12?mm-12:mm,r=val(yy,mn);
        if(r===null){ok=false;break}
        f*=1+r/div;
      }
      if(ok) F[m]=f;
    }
  }
  return F;
}
function perfCompute(cfg,dimVal){
  const warns=[];
  const act=srcMonthly(cfg.actual,dimVal);
  const pSrc=cfg.prior&&cfg.prior.g?cfg.prior:cfg.actual;
  const pri=srcMonthly(pSrc,dimVal);
  let Y=cfg.year?+cfg.year:null;
  const years=[...new Set([...act.keys()].map(k=>Math.floor(k/100)))].sort((a,b)=>a-b);
  if(!Y||!years.includes(Y)) Y=years[years.length-1]||null;
  if(!Y) return {Y:null,years,warns:['Gerçekleşen tablosundan tarih ve tutar okunamadı.'],months:[]};
  const F=inflationFactors(cfg,Y,warns);
  const rev=srcMonthly(cfg.revenue,''),bud=srcMonthly(cfg.budget,dimVal&&cfg.budget.dim?dimVal:''),bRevS=cfg.budgetRev&&cfg.budgetRev.g?cfg.budgetRev:null,bRev=srcMonthly(bRevS,'');
  const months=[];
  for(let m=1;m<=12;m++){
    const r={m,q:Math.ceil(m/3),py:getM(pri,Y-1,m),f:F[m],a:getM(act,Y,m),rev:getM(rev,Y,m),revPy:getM(rev,Y-1,m),bc:getM(bud,Y,m),br:getM(bRev,Y,m)};
    r.pyi=r.py!==null&&r.f!==null?r.py*r.f:null;
    r.closed=r.a!==null?1:0;
    months.push(r);
  }
  const noF=months.filter(r=>r.closed&&r.f===null).map(r=>TR_MONTH_NAMES[r.m-1]);
  if(noF.length&&(cfg.inflation.g||cfg.inflation.kind==='fixed')) warns.push(`Enflasyonu eksik aylar iyileşme hesabına girmedi: ${noF.join(', ')}.`);
  const noP=months.filter(r=>r.closed&&r.py===null).map(r=>TR_MONTH_NAMES[r.m-1]);
  if(noP.length) warns.push(`${Y-1} verisi olmayan aylar kıyaslanamadı: ${noP.join(', ')}.`);
  return {Y,years,warns,months,hasRev:rev.size>0,hasBudget:bud.size>0,hasBudRev:bRev.size>0,hasInf:months.some(r=>r.f!==null)};
}
const TR_MONTH_NAMES_TR=['Ocak','Şubat','Mart','Nisan','Mayıs','Haziran','Temmuz','Ağustos','Eylül','Ekim','Kasım','Aralık'],TR_MONTH_NAMES_EN=['January','February','March','April','May','June','July','August','September','October','November','December'];
const TR_MONTH_NAMES=new Proxy([],{get:(o,k)=>{const a=LANG==='en'?TR_MONTH_NAMES_EN:TR_MONTH_NAMES_TR;const v=a[k];return typeof v==='function'?v.bind(a):v}});
const PCT=x=>x===null||x===undefined?'':`${x<0?'-':''}${pctS(nf2.format(Math.abs(x*100)))}`;
const NUM=x=>x===null||x===undefined?'':new Intl.NumberFormat('tr-TR',{maximumFractionDigits:0}).format(x);
const sumOf=(list,k)=>list.reduce((a,r)=>a+(r[k]===null?0:r[k]),0);
const hasAny=(list,k)=>list.some(r=>r[k]!==null);
/* Satırın türetilen hesapları; aylık ve toplam satırlar aynı kuralı kullanır */
function perfDerive(o){
  o.g=o.a!==null&&o.pyi!==null?o.pyi-o.a:o.g??null;
  o.gp=o.g!==null&&o.pyi?o.g/o.pyi:null;
  o.nom=o.a!==null&&o.py?o.a/o.py-1:null;
  o.sap=o.a!==null&&o.bc!==null?o.a-o.bc:o.sap??null;
  o.sapP=o.sap!==null&&o.bc?o.sap/o.bc:null;
  o.diff=o.ratio!==null&&o.bRatio!==null?(o.ratio-o.bRatio)*100:null;
  return o;
}
function perfMonthRow(r){
  return perfDerive({label:TR_MONTH_NAMES[r.m-1],...r,ratio:r.a!==null&&r.rev?r.a/r.rev:null,pyRatio:r.py!==null&&r.revPy?r.py/r.revPy:null,bRatio:r.bc!==null&&r.br?r.bc/r.br:null,count:r.closed});
}
function perfRoll(label,list){
  const c=list.filter(r=>r.closed);
  const need=list.length;
  if(!c.length) return {label,empty:true,count:0,need,py:null,f:null,pyi:null,a:null,g:null,gp:null,nom:null,rev:null,ratio:null,revPy:null,pyRatio:null,bc:null,br:null,bRatio:null,diff:null,sap:null,sapP:null};
  const withI=c.filter(r=>r.pyi!==null);
  const o={label,count:c.length,need,
    py:hasAny(c,'py')?sumOf(c,'py'):null,pyi:withI.length?sumOf(withI,'pyi'):null,a:sumOf(c,'a'),
    rev:hasAny(c,'rev')?sumOf(c,'rev'):null,revPy:hasAny(c,'revPy')?sumOf(c,'revPy'):null,
    bc:hasAny(c,'bc')?sumOf(c,'bc'):null,br:hasAny(c,'br')?sumOf(c,'br'):null};
  const pyI=sumOf(withI,'py');
  o.f=pyI&&o.pyi!==null?o.pyi/pyI:null;
  const G=withI.reduce((a,r)=>a+(r.pyi-r.a),0);
  o.g=withI.length?G:null;
  o.gp=o.g!==null&&o.pyi?o.g/o.pyi:null;
  o.nom=o.py?o.a/o.py-1:null;
  o.ratio=o.rev?sumOf(c.filter(r=>r.rev!==null),'a')/o.rev:null;
  o.pyRatio=o.revPy?sumOf(c.filter(r=>r.revPy!==null),'py')/o.revPy:null;
  o.bRatio=o.br?sumOf(c.filter(r=>r.br!==null),'bc')/o.br:null;
  o.diff=o.ratio!==null&&o.bRatio!==null?(o.ratio-o.bRatio)*100:null;
  const wb=c.filter(r=>r.bc!==null);
  o.sap=wb.length?wb.reduce((a,r)=>a+(r.a-r.bc),0):null;
  o.sapP=o.sap!==null&&o.bc?o.sap/o.bc:null;
  return o;
}
function perfRows(res,view){
  if(view==='month') return res.months.map(perfMonthRow);
  if(view==='quarter') return [1,2,3,4].map(q=>perfRoll(`${q}. çeyrek`,res.months.filter(r=>r.q===q)));
  return [perfRoll(`${res.Y}`,res.months)];
}
/* ---------- Arayüz ---------- */
function srcEditor(key,cfg){
  const def=SRC_DEFS[key],s=cfg[key];
  const gs=groupsOn();
  const upd=fn=>{fn();perfSave();renderPerf()};
  const tSel=el('select',{'aria-label':`${def.label} tablosu`,onchange:e=>upd(()=>{
    const g=e.target.value||null;
    if(key==='inflation') Object.assign(s,g?newSource(g,['tufe','enflasyon','endeks','oran','deger','cpi']):{g:null});
    else cfg[key]=newSource(g,['opex','gider','maliyet','ciro','gelir','tutar','butce']);
  })},[...(def.req?[]:[['',key==='prior'?'Aynı tablo':'Yok']]),...gs.map(g=>[g,getWS(g).label])].map(([v,t])=>el('option',{value:v,text:t})));
  tSel.value=s.g||'';
  const f=[el('label',{class:'fxf'},el('span',{text:'Tablo'}),tSel)];
  if(s.g&&gs.includes(s.g)){
    const w=getWS(s.g),opt=list=>list.map(c=>el('option',{value:c.name,text:c.name}));
    const sel=(k,label,cols,blank)=>{
      const x=el('select',{onchange:e=>upd(()=>{s[k]=e.target.value||null;if(k==='fCol')s.fVals=[]})},blank?el('option',{value:'',text:blank}):null,opt(cols));
      x.value=s[k]||'';
      return el('label',{class:'fxf'},el('span',{text:label}),x);
    };
    const dates=dateColsOf(w);
    f.push(sel('date','Tarih',dates,dates.length?'Yıl ve ay ayrı sütunlarda':'Tarih sütunu yok, yıl ve ay kullanılacak'));
    if(!s.date){
      f.push(sel('year','Yıl sütunu',w.cols.filter(c=>!c.source),'Seç'),sel('month','Ay sütunu',w.cols.filter(c=>!c.source),'Seç'));
    }
    f.push(sel('val',key==='inflation'?'Değer sütunu':'Tutar sütunu',numColsOf(w),numColsOf(w).length?null:'Sayı sütunu yok'));
    if(def.dim) f.push(sel('dim','Kırılım (kalem)',w.cols.filter(c=>c.type==='category'||c.type==='text'),'Yok'));
    f.push(sel('fCol','Yalnız şu satırlar',w.cols.filter(c=>c.type==='category'||c.type==='text'),'Hepsi'));
  }
  const box=el('div',{class:'perfsrc'},el('h4',{text:def.label}),def.hint?el('p',{class:'finding',text:def.hint}):null);
  if(key==='inflation'){
    const k=el('select',{onchange:e=>upd(()=>{s.kind=e.target.value})},INF_KINDS.map(([v,t])=>el('option',{value:v,text:t})));k.value=s.kind;
    box.append(el('div',{class:'fxform'},el('label',{class:'fxf'},el('span',{text:'Enflasyon nasıl verili'}),k)));
    if(s.kind==='fixed'){
      const i=el('input',{type:'text','aria-label':'Yıllık enflasyon yüzdesi',onchange:e=>upd(()=>{s.fixed=e.target.value})});i.value=s.fixed||'';
      box.append(el('div',{class:'fxform'},el('label',{class:'fxf'},el('span',{text:'Yıllık enflasyon %'}),i)));
      return box;
    }
    if(s.kind!=='index'){
      const sc=el('select',{onchange:e=>upd(()=>{s.scale=e.target.value})},[['auto','Otomatik anla'],['pct','65 = %65'],['ratio','0,65 = %65']].map(([v,t])=>el('option',{value:v,text:t})));sc.value=s.scale||'auto';
      box.append(el('div',{class:'fxform'},el('label',{class:'fxf'},el('span',{text:'Değerlerin biçimi'}),sc)));
    }
  }
  box.append(el('div',{class:'fxform'},f));
  if(s.g&&s.fCol&&gs.includes(s.g)){
    const w=getWS(s.g),c=wsOf(w,s.fCol);
    if(c){
      const vals=[...new Set(Array.from({length:w.N},(_,i)=>textOf(c,i)).filter(Boolean))].slice(0,60);
      const set=new Set(s.fVals||[]);
      box.append(el('div',{class:'fxchecks'},vals.map(v=>{
        const i=el('input',{type:'checkbox',onchange:e=>upd(()=>{e.target.checked?set.add(v):set.delete(v);s.fVals=[...set]})});i.checked=set.has(v);
        return el('label',{class:'toggle'},i,el('span',{text:v}));
      })));
    }
  }
  return box;
}
function perfTable(rows,res,cfg,first){
  const hasI=res.hasInf,hasR=res.hasRev,hasB=res.hasBudget,hasBR=res.hasBudRev;
  const cols=[[first||'Dönem',r=>r.label+(!first&&r.need&&r.count&&r.count<r.need?` (${r.count}/${r.need} ay)`:''),0],
    [`${res.Y-1} gerçekleşen`,r=>NUM(r.py),1]];
  if(hasI) cols.push(['Enflasyon çarpanı',r=>r.f===null||r.f===undefined?'':nf2.format(r.f),1],['Enflasyonlu '+(res.Y-1),r=>NUM(r.pyi),1]);
  cols.push([`${res.Y} gerçekleşen`,r=>NUM(r.a),1],['Nominal değişim',r=>PCT(r.nom),1]);
  if(hasI) cols.push(['İyileşme tutarı',r=>NUM(r.g),1],['İyileşme oranı',r=>PCT(r.gp),2]);
  if(hasR) cols.push(['Ciro',r=>NUM(r.rev),1],['Gider/Ciro',r=>PCT(r.ratio),1],[`${res.Y-1} Gider/Ciro`,r=>PCT(r.pyRatio),1]);
  if(hasB) cols.push(['Bütçe gideri',r=>NUM(r.bc),1],['Bütçe sapması',r=>NUM(r.sap),3],['Sapma %',r=>PCT(r.sapP),3]);
  if(hasBR) cols.push(['Bütçe Gider/Ciro',r=>PCT(r.bRatio),1],['Bütçeye fark (puan)',r=>r.diff===null||r.diff===undefined?'':nf2.format(r.diff),3]);
  const tone=(c,r)=>{
    if(c[2]===2&&r.gp!==null&&r.gp!==undefined) return r.gp>=0?' good':' bad';
    if(c[2]===3){const v=c[0]==='Bütçeye fark (puan)'?r.diff:r.sap;if(v!==null&&v!==undefined)return v<=0?' good':' bad'}
    return '';
  };
  return el('div',{class:'tw perft'},el('table',{class:'t'},
    el('thead',null,el('tr',null,cols.map(c=>el('th',{class:c[2]?'n':'',text:c[0]})))),
    el('tbody',null,rows.map(r=>el('tr',{class:r.empty?'off':''},cols.map(c=>el('td',{class:(c[2]?'n':'')+tone(c,r),text:r.empty&&c[2]?'':c[1](r)})))))));
}
const perfCharts=new Map();
function drawPerfCharts(host,rows,res){
  perfCharts.forEach(c=>c.destroy());perfCharts.clear();
  host.textContent='';
  const P=pal(),labels=rows.map(r=>r.label),queue=[];
  const panel=(title,finding,ds,type,fmt,legend)=>{
    const c=el('canvas',{role:'img','aria-label':title});
    host.append(el('div',{class:'perfchart'},el('h4',{text:title}),el('p',{class:'finding',text:finding||'\u00a0'}),legend?legendRow(ds.map(d=>[d.label,d.borderColor||d.backgroundColor])):el('div',{class:'legend'},el('span',{text:'\u00a0'})),el('div',{class:'plot',style:'height:220px'},c)));
    const opt=baseOptions();
    opt.scales={x:noGrid(axis({ticks:{color:P.muted,font:{size:12},maxRotation:0,autoSkip:true}})),y:axis({beginAtZero:true,ticks:{color:P.muted,font:{size:12},maxTicksLimit:5,callback:fmt}})};
    opt.interaction={mode:'index',intersect:false};
    opt.plugins.tooltip.callbacks={label:x=>`${x.dataset.label}: ${fmt(x.parsed.y)}`};
    queue.push(()=>perfCharts.set(title,new Chart(c,{type,data:{labels,datasets:ds},options:opt})));
  };
  const cmp=x=>fmtCompact(x);
  const pct=x=>PCT(x/100);
  const bar=(label,color,key)=>({label,backgroundColor:color,hoverBackgroundColor:color,borderColor:color,maxBarThickness:26,borderRadius:{topLeft:3,topRight:3},borderSkipped:false,data:rows.map(r=>r[key]??null)});
  const line=(label,color,key)=>({label,borderColor:color,backgroundColor:color,borderWidth:2,pointRadius:3,spanGaps:false,tension:0,data:rows.map(r=>r[key]===null||r[key]===undefined?null:r[key]*100)});
  if(res.hasInf) panel('Enflasyonlu geçen yıl ve bu yıl',null,[bar(`Enflasyonlu ${res.Y-1}`,P.cat[0],'pyi'),bar(`${res.Y} gerçekleşen`,P.cat[1],'a')],'bar',cmp,true);
  else panel('Geçen yıl ve bu yıl',null,[bar(`${res.Y-1}`,P.cat[0],'py'),bar(`${res.Y}`,P.cat[1],'a')],'bar',cmp,true);
  if(res.hasInf){
    const d={label:'İyileşme oranı',data:rows.map(r=>r.gp===null||r.gp===undefined?null:r.gp*100),backgroundColor:P.cat[2],hoverBackgroundColor:P.cat[2],maxBarThickness:26,borderRadius:3};
    panel('İyileşme oranı','Sıfırın üstü: maliyet enflasyonun altında kaldı.',[d],'bar',pct,false);
  }
  if(res.hasRev){
    const ds=[line('Gider/Ciro',P.cat[1],'ratio'),line(`${res.Y-1}`,P.cat[0],'pyRatio')];
    if(res.hasBudRev) ds.push(line('Bütçe',P.cat[2],'bRatio'));
    panel('Gider/Ciro oranı',null,ds,'line',pct,true);
  }
  queue.forEach(f=>f());
}
function renderPerf(){
  const box=$('perfPanel');box.textContent='';
  perfLoad();
  const cfg=PERF.cfg;
  const dimCol=cfg.actual.dim&&cfg.actual.g?wsOf(getWS(cfg.actual.g),cfg.actual.dim):null;
  const dimVals=dimCol?[...new Set(Array.from({length:getWS(cfg.actual.g).N},(_,i)=>textOf(dimCol,i)).filter(Boolean))]:[];
  if(!dimVals.includes(PERF.dim)) PERF.dim='';
  const res=perfCompute(cfg,PERF.dim);
  box.append(el('div',{class:'fxhead'},el('div',null,el('h2',{text:'Analiz'}),el('p',{class:'finding',text:'İyileşme oranı = (enflasyonla genişletilmiş geçen yıl − bu yıl) / enflasyonla genişletilmiş geçen yıl. Pozitifse maliyet enflasyonun altında kalmıştır. Çeyrek ve yılda yalnız gerçekleşeni olan aylar kıyaslanır.'})),
    res.Y?el('button',{class:'btn main',type:'button',text:"Excel'e aktar (formüllü)",onclick:()=>downloadPerf(cfg,res)}):null));
  const form=el('details',{class:'perfcfg',open:PERF.open},el('summary',{text:'Kaynaklar ve ayarlar'}));
  form.addEventListener('toggle',()=>{PERF.open=form.open});
  const grid=el('div',{class:'perfgrid'});
  Object.keys(SRC_DEFS).forEach(k=>grid.append(srcEditor(k,cfg)));
  form.append(grid);
  if(groupsOn().length<2) form.append(el('p',{class:'finding',text:'Enflasyon, ciro veya bütçe başka dosyadaysa onları da ekle.'}),el('button',{class:'btn line',type:'button',text:'Dosya ekle',onclick:()=>$('addFile').click()}));
  box.append(form);
  const bar=el('div',{class:'perfbar'});
  if(res.years.length){
    const ys=el('select',{'aria-label':'Yıl',onchange:e=>{cfg.year=e.target.value;perfSave();renderPerf()}},res.years.map(y=>el('option',{value:y,text:y})));ys.value=res.Y;
    bar.append(el('label',{class:'fxf inl'},el('span',{text:'Yıl'}),ys));
  }
  [['month','Aylık'],['quarter','Çeyreklik'],['year','Yıllık']].forEach(([v,t])=>bar.append(el('button',{class:'chip'+(PERF.view===v?' on':''),type:'button','aria-pressed':String(PERF.view===v),text:t,onclick:()=>{PERF.view=v;renderPerf()}})));
  if(dimVals.length){
    const d=el('select',{'aria-label':'Kalem',onchange:e=>{PERF.dim=e.target.value;renderPerf()}},[['','Tüm kalemler'],...dimVals.map(v=>[v,v])].map(([v,t])=>el('option',{value:v,text:t})));d.value=PERF.dim;
    bar.append(el('label',{class:'fxf inl'},el('span',{text:'Kalem'}),d));
  }
  box.append(bar);
  res.warns.forEach(w=>box.append(el('p',{class:'fxnote',text:w})));
  if(!res.Y) return;
  const rows=perfRows(res,PERF.view);
  /* Özet kartları */
  const yr=perfRoll(`${res.Y}`,res.months);
  const kp=[];
  if(yr.count<12&&yr.count>0) kp.push(['Kıyaslanan dönem',`${TR_MONTH_NAMES[res.months.find(r=>r.closed).m-1]}–${TR_MONTH_NAMES[[...res.months].reverse().find(r=>r.closed).m-1]} ${res.Y}`]);
  if(res.hasInf) kp.push(['İyileşme oranı',PCT(yr.gp)],['İyileşme tutarı',NUM(yr.g)]);
  kp.push(['Nominal değişim',PCT(yr.nom)]);
  if(res.hasRev) kp.push(['Gider/Ciro',PCT(yr.ratio)]);
  if(res.hasBudget) kp.push(['Bütçe sapması',NUM(yr.sap)]);
  if(res.hasBudRev) kp.push(['Bütçeye fark (puan)',yr.diff===null?'':nf2.format(yr.diff)]);
  box.append(el('div',{class:'dsum'},kp.map(([l,v])=>el('div',null,el('span',{text:l}),el('b',{text:v||'—'})))));
  const charts0=el('div',{class:'perfcharts'});
  box.append(charts0,perfTable(rows,res,cfg));
  if(res.hasBudget) box.append(el('p',{class:'finding',text:'Bütçe sapması = gerçekleşen − bütçe. Eksi değer bütçenin altında kalındığını gösterir.'}));
  drawPerfCharts(charts0,rows,res);
  /* Kalem tablosu */
  if(dimVals.length&&!PERF.dim){
    const list=dimVals.map(v=>{const r=perfCompute(cfg,v);return {v,o:r.Y===res.Y?perfRoll(v,r.months):null}}).filter(x=>x.o);
    list.sort((a,b)=>(b.o.a||0)-(a.o.a||0));
    box.append(el('h3',{text:`Kalem bazında, ${res.Y}`}),perfTable(list.map(x=>x.o),res,cfg,'Kalem'));
  }
}
/* ---------- Excel: girdiler değer, hesaplar formül ---------- */
const PERF_HEAD=['Dönem','Çeyrek','Geçen yıl','Enf. çarpanı','Enflasyonlu geçen yıl','Bu yıl','İyileşme tutarı','İyileşme oranı','Nominal değişim','Ciro','Gider/Ciro','Geçen yıl ciro','Geçen yıl Gider/Ciro','Bütçe gideri','Bütçe cirosu','Bütçe Gider/Ciro','Bütçeye fark (puan)','Bütçe sapması','Sapma %','Kapanan ay','Ciro var','GY ciro var','Bütçe ciro var','Enf var'];
const M1=6,M2=17;
function perfSumF(col,q,extra){
  const c=`$${col}$${M1}:$${col}$${M2}`;
  return `SUMIFS(${c},${q?`$B$${M1}:$B$${M2},${q},`:''}$T$${M1}:$T$${M2},1${extra?`,$${extra}$${M1}:$${extra}$${M2},1`:''})`;
}
function perfRollFormulas(r,q){
  return {C:perfSumF('C',q),D:`IF(${perfSumF('C',q,'X')}=0,"",E${r}/${perfSumF('C',q,'X')})`,E:perfSumF('E',q),F:perfSumF('F',q),G:perfSumF('G',q),H:`IF(E${r}=0,"",G${r}/E${r})`,I:`IF(C${r}=0,"",F${r}/C${r}-1)`,
    J:perfSumF('J',q),K:`IF(J${r}=0,"",${perfSumF('F',q,'U')}/J${r})`,L:perfSumF('L',q),M:`IF(L${r}=0,"",${perfSumF('C',q,'V')}/L${r})`,N:perfSumF('N',q),O:perfSumF('O',q),P:`IF(O${r}=0,"",${perfSumF('N',q,'W')}/O${r})`,
    Q:`IF(OR(K${r}="",P${r}=""),"",(K${r}-P${r})*100)`,R:perfSumF('R',q),S:`IF(N${r}=0,"",R${r}/N${r})`,T:`COUNTIFS(${q?`$B$${M1}:$B$${M2},${q},`:''}$T$${M1}:$T$${M2},1)`};
}
function perfMonthFormulas(r){
  return {E:`IF(OR(C${r}="",D${r}=""),"",C${r}*D${r})`,G:`IF(OR(E${r}="",F${r}=""),"",E${r}-F${r})`,H:`IF(OR(G${r}="",E${r}=0),"",G${r}/E${r})`,I:`IF(OR(C${r}="",F${r}="",C${r}=0),"",F${r}/C${r}-1)`,
    K:`IF(OR(F${r}="",J${r}="",J${r}=0),"",F${r}/J${r})`,M:`IF(OR(C${r}="",L${r}="",L${r}=0),"",C${r}/L${r})`,P:`IF(OR(N${r}="",O${r}="",O${r}=0),"",N${r}/O${r})`,
    Q:`IF(OR(K${r}="",P${r}=""),"",(K${r}-P${r})*100)`,R:`IF(OR(F${r}="",N${r}=""),"",F${r}-N${r})`,S:`IF(OR(R${r}="",N${r}=0),"",R${r}/N${r})`,T:`IF(ISNUMBER(F${r}),1,0)`,U:`IF(ISNUMBER(J${r}),1,0)`,V:`IF(ISNUMBER(L${r}),1,0)`,W:`IF(ISNUMBER(O${r}),1,0)`,X:`IF(ISNUMBER(E${r}),1,0)`};
}
const PERF_KEYS={C:'py',D:'f',E:'pyi',F:'a',G:'g',H:'gp',I:'nom',J:'rev',K:'ratio',L:'revPy',M:'pyRatio',N:'bc',O:'br',P:'bRatio',Q:'diff',R:'sap',S:'sapP',T:'count'};
const PERF_FMT={C:'#,##0',D:'0.0000',E:'#,##0',F:'#,##0',G:'#,##0',H:'0.0%',I:'0.0%',J:'#,##0',K:'0.0%',L:'#,##0',M:'0.0%',N:'#,##0',O:'#,##0',P:'0.0%',Q:'0.00',R:'#,##0',S:'0.0%'};
function perfSheet(res,cfg){
  const ws={},put=(a,c)=>{ws[a]=c};
  put('A1',{t:'s',v:`Analiz ${res.Y}`});
  put('A2',{t:'s',v:'İyileşme oranı = (enflasyonlu geçen yıl - bu yıl) / enflasyonlu geçen yıl. Gri sütunlar yardımcıdır.'});
  put('A3',{t:'s',v:PERF.dim?`Kalem: ${PERF.dim}`:'Tüm kalemler'});
  const letters=PERF_HEAD.map((_,i)=>colLetter(i));
  const head=r=>PERF_HEAD.forEach((h,i)=>put(letters[i]+r,{t:'s',v:h}));
  const num=(a,v,z,f)=>{
    const c=v===null||v===undefined||v===''?{t:'s',v:''}:{t:'n',v};
    if(c.t==='n'&&z) c.z=z;
    if(f) c.f=f;
    if(!f&&c.t==='s') return;
    put(a,c);
  };
  head(5);
  res.months.map(perfMonthRow).forEach((o,i)=>{
    const r=M1+i,F=perfMonthFormulas(r);
    put('A'+r,{t:'s',v:o.label});put('B'+r,{t:'n',v:o.q});
    ['C','D','F','J','L','N','O'].forEach(L=>num(L+r,o[PERF_KEYS[L]],PERF_FMT[L]));
    ['E','G','H','I','K','M','P','Q','R','S'].forEach(L=>num(L+r,o[PERF_KEYS[L]],PERF_FMT[L],F[L]));
    num('T'+r,o.closed,null,F.T);
    num('U'+r,o.rev!==null?1:0,null,F.U);num('V'+r,o.revPy!==null?1:0,null,F.V);num('W'+r,o.br!==null?1:0,null,F.W);num('X'+r,o.pyi!==null?1:0,null,F.X);
  });
  const roll=(r,label,o,q)=>{
    put('A'+r,{t:'s',v:label});if(q)put('B'+r,{t:'n',v:q});
    const F=perfRollFormulas(r,q);
    Object.keys(F).forEach(L=>{
      const key=PERF_KEYS[L];let v=o[key];
      /* Formül 0 üretebilir, boş veriyi 0 olarak önbelleğe yaz */
      if(v===null||v===undefined) v=['D','H','I','K','M','P','Q','S'].includes(L)?'':0;
      num(L+r,v,PERF_FMT[L],F[L]);
    });
  };
  put('A20',{t:'s',v:'Çeyreklik (yalnız kapanan aylar)'});head(21);
  [1,2,3,4].forEach(q=>roll(21+q,`${q}. çeyrek`,perfRoll('',res.months.filter(r=>r.q===q)),q));
  put('A27',{t:'s',v:'Yıllık (yalnız kapanan aylar)'});head(28);
  roll(29,String(res.Y),perfRoll('',res.months),0);
  ws['!ref']='A1:X29';
  const hide=new Set();
  if(!res.hasInf) ['D','E','G','H'].forEach(x=>hide.add(x));
  if(!res.hasRev) ['J','K','L','M'].forEach(x=>hide.add(x));
  if(!res.hasBudget) ['N','R','S'].forEach(x=>hide.add(x));
  if(!res.hasBudRev) ['O','P','Q'].forEach(x=>hide.add(x));
  ['B','U','V','W','X'].forEach(x=>hide.add(x));
  ws['!cols']=letters.map((L,i)=>({wch:i===0?22:13,hidden:hide.has(L)}));
  return ws;
}
function downloadPerf(cfg,res){
  const wb=XLSX.utils.book_new();
  XLSX.utils.book_append_sheet(wb,perfSheet(res,cfg),'Analiz');
  const dc=cfg.actual.dim&&cfg.actual.g?wsOf(getWS(cfg.actual.g),cfg.actual.dim):null;
  if(dc&&!PERF.dim){
    const w=getWS(cfg.actual.g),vals=[...new Set(Array.from({length:w.N},(_,i)=>textOf(dc,i)).filter(Boolean))];
    const aoa=[['Kalem',`${res.Y-1}`,`Enflasyonlu ${res.Y-1}`,`${res.Y}`,'İyileşme tutarı','İyileşme oranı','Nominal değişim','Gider/Ciro','Bütçe gideri','Bütçe sapması','Sapma %']];
    vals.forEach(v=>{const r=perfCompute(cfg,v);if(r.Y!==res.Y)return;const o=perfRoll(v,r.months);const pc=x=>x===null||x===undefined?null:{t:'n',v:x,z:'0.0%'};aoa.push([v,o.py,o.pyi,o.a,o.g,pc(o.gp),pc(o.nom),pc(o.ratio),o.bc,o.sap,pc(o.sapP)])});
    const k=XLSX.utils.aoa_to_sheet(aoa);k['!cols']=aoa[0].map((_,i)=>({wch:i?14:22}));
    XLSX.utils.book_append_sheet(wb,k,'Kalemler');
  }
  const buf=XLSX.write(wb,{bookType:'xlsx',type:'array',compression:true});
  const url=URL.createObjectURL(new Blob([buf],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'}));
  const a=el('a',{download:`Analiz ${res.Y}.xlsx`,href:url});
  document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),2000);
}
