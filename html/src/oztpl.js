'use strict';
/* Özet: hazır şablondan kurma.
   Şablon = sabit düzen + doldurulacak yuvalar. Yuvalar önce değerlerden bulunan rollerle doldurulur,
   tür kuralı uymayan sütun önerilmez; aynı değer sınıfındaki adaylar arasında başlık yalnızca eşitliği bozar.
   Onaylanan eşleştirme sütun yapısına göre saklanır. Tanımlar oz_tpl.json'dadır (Excel eklentisiyle ortak). */
const OZT_NUMT=new Set(['measure','int','small','avg','any','rate','plan','qty','price','value','thr']);
const OZT_DATET=new Set(['date','move','expiry','snap']);
const ozTplName=t=>LANG==='en'?t.en:t.name;
const ozSlotName=s=>LANG==='en'?s.en:s.l;
function ozTplById(id){return (OZ_TPLS||[]).find(t=>t.id===id)||null}
function ozHint(c,words){if(!words||!c)return false;const f=fold(c.name);return words.some(w=>{const x=fold(w);return x.length>=4?f.includes(x):f.split(/[^a-z0-9]+/).includes(x)})}
/* Bir yuvaya uyan sütunlar, değer sınıflarına (kademe) ayrılmış hâlde: [[{c,why}],...] */
function ozTplTiers(s,R,main){
  const cols=STATE.columns,nums=cols.filter(c=>c.uniq>1&&(c.type==='number'||(c.type==='category'&&ozNumVals(c)))),dates=cols.filter(c=>c.type==='date'&&c.uniq>0);
  const dims=cols.filter(c=>ozIsDim(c)&&c.type!=='id'&&c.uniq>=2&&c.uniq<=200);
  const meas=nums.filter(c=>!ozRate(c)),bySum=a=>a.slice().sort((x,y)=>Math.abs(ozStats(y).sum)-Math.abs(ozStats(x).sum));
  const W=(arr,why)=>arr.filter(Boolean).map(c=>({c,why}));
  const tr=LANG==='en'?{
    main:'main measure in automatic reading',big:'largest total',plan:'moves with the main measure and uses rounder numbers',close:'total close to the main measure',
    int:'whole numbers, can be added up',small:'small count that rises with the main measure',smallx:'whole numbers, much smaller than the main measure',avg:'decimal measurement with a narrow spread (averaged)',
    rate:'looks like a rate or score',num:'numeric column',date:'date of the records',odate:'another date column',exp:'dates reaching into the future',move:'record date (age)',snap:'few dates, same items repeat on each',
    qty:'quantity in automatic reading',price:'decimal unit value (value = quantity × unit)',value:'equals quantity × unit',thr:'quantity falls below it in some rows',item:'different on almost every row',dim:'explains the main measure best',dimx:'category column',status:'few distinct values'}:{
    main:'otomatik okumada ana ölçü',big:'en büyük toplam',plan:'ana ölçüyle birlikte gidiyor, daha yuvarlak sayılar',close:'toplamı ana ölçüye yakın',
    int:'tam sayı, toplanabilir',small:'ana ölçüyle birlikte artan küçük sayım',smallx:'tam sayı, ana ölçüden çok küçük',avg:'kesirli, dar dağılımlı ölçüm (ortalaması alınır)',
    rate:'oran ya da puan gibi',num:'sayı sütunu',date:'kayıtların tarihi',odate:'başka bir tarih sütunu',exp:'ileriye uzanan tarihler',move:'kayıt tarihi (yaş hesabı)',snap:'az sayıda tarih, her tarihte aynı kalemler',
    qty:'otomatik okumada miktar',price:'kesirli birim değer (değer = miktar × birim)',value:'miktar × birim ile aynı',thr:'miktar bazı satırlarda bunun altında',item:'neredeyse her satırda farklı',dim:'ana ölçüyü en iyi açıklıyor',dimx:'kategori sütunu',status:'az sayıda farklı değer'};
  const mSum=main&&ozStats(main).sum;
  switch(s.t){
    case 'date':return [W([R.date||(R.move&&!R.expiry?R.move:null)],tr.date),W(dates.filter(c=>c!==R.expiry).sort((a,b)=>b.uniq-a.uniq),tr.odate),W(dates,tr.odate)];
    case 'move':return [W([R.move],tr.move)];
    case 'expiry':return [W([R.expiry],tr.exp)];
    case 'snap':return [W([R.series?R.date:null],tr.snap)];
    case 'measure':return [W([R.main&&!ozRate(R.main)?R.main:null],tr.main),W(bySum(meas),tr.big)];
    case 'plan':{
      const t=[W([R.target],tr.plan)];
      if(main){const c=meas.filter(x=>x!==main&&mSum&&Math.abs(ozStats(x).sum/mSum-1)<=0.6&&(ozCorrN(x,main)||0)>=0.5);t.push(W(c,tr.close))}
      return t}
    case 'int':return [W(bySum(meas.filter(c=>ozStats(c).int>=0.95)),tr.int)];
    case 'small':{const t=[W((R.ratios||[]).map(q=>q.num),tr.small)];
      if(main&&mSum) t.push(W(bySum(meas.filter(c=>c!==main&&ozStats(c).int>=0.95&&ozStats(c).sum>0&&ozStats(c).sum<mSum*0.3)),tr.smallx));return t}
    case 'avg':return [W(nums.filter(c=>ozMeanLike(c)),tr.avg),W(nums,tr.num)];
    case 'rate':return [W(nums.filter(c=>ozRate(c)),tr.rate),W(nums.filter(c=>ozMeanLike(c)),tr.avg)];
    case 'any':return [W(nums,tr.num)];
    case 'qty':return [W([R.qty],tr.qty),W(bySum(meas.filter(c=>ozStats(c).int>=0.95)),tr.int)];
    case 'price':return [W([R.price],tr.price)];
    case 'value':return [W([R.value],tr.value)];
    case 'thr':return [W([R.minL?STATE.byName.get(R.minL.name):null],tr.thr)];
    case 'item':return [W([R.item],tr.item)];
    case 'status':return [W(dims.filter(c=>c.uniq<=8),tr.status)];
    case 'dim':return [W(R.dims,tr.dim).map(x=>({...x,eta:main?ozEta(x.c,main):0})),W(dims,tr.dimx)];
  }
  return [];
}
/* Yuva için seçilebilecek bütün sütunlar (onay ekranındaki liste) */
function ozTplOptions(s){
  const cols=STATE.columns;
  if(OZT_DATET.has(s.t)) return cols.filter(c=>c.type==='date');
  if(OZT_NUMT.has(s.t)) return cols.filter(c=>c.type==='number'||(c.type==='category'&&ozNumVals(c)));
  if(s.t==='item') return cols.filter(c=>ozIsDim(c));
  return cols.filter(c=>ozIsDim(c)&&c.type!=='id');
}
/* Otomatik eşleştirme: zorunlu yuvalar önce; bir sütun bir yuvaya */
function ozTplAuto(t){
  const R=ozRoles(),used=new Set(),map={},why={};
  const PRI={snap:0,expiry:0,item:1,thr:1,price:1,value:1,qty:0,main:0,date:2,move:3};const pri=s=>s.k==='main'?-1:(PRI[s.t]??4);
  const order=t.slots.slice().sort((a,b)=>(b.req||0)-(a.req||0)||pri(a)-pri(b));let score=0,wsum=0;const GEN=new Set(['measure','date','dim','any','status']);
  order.forEach(s=>{
    const w=GEN.has(s.t)?0.5:1;wsum+=w;
    const main=map.main?STATE.byName.get(map.main):null;
    let ti=0;
    for(const tier of ozTplTiers(s,R,main)){
      let free=tier.filter(x=>x.c&&!used.has(x.c));ti++;
      if(!free.length) continue;
      /* Kırılımda sıra değerden gelir (açıklama payı); yalnız birbirine çok yakın olanlar eşit sayılır */
      if(free[0].eta!==undefined){const top=Math.max(...free.map(x=>x.eta));free=free.filter(x=>x.eta>=top-0.02).concat(free.filter(x=>x.eta<top-0.02))}
      const tie=free[0].eta!==undefined?free.filter(x=>x.eta>=Math.max(...free.map(y=>y.eta))-0.02):free;
      /* Aynı değer sınıfında başlık eşitliği bozar */
      const hit=tie.find(x=>ozHint(x.c,s.hint));const pick=hit||free[0];
      score+=w*(ti===1?1:0.5);
      map[s.k]=pick.c.name;why[s.k]=pick.why+(hit&&free.length>1&&hit!==free[0]?(LANG==='en'?' · header hint broke the tie':' · eşitliği başlık bozdu'):'');used.add(pick.c);break;
    }
  });
  /* Uyum yalnız değerlerden: ayırt edici yuva (plan, küçük sayım, ölçüm, stok alanları) 1, genel yuva 0,5 ağırlık;
     güçlü (ilk sınıf) eşleşme tam, zayıf yarım puan; veri türü uymazsa düşer */
  let fit=wsum?score/wsum:0;
  if(t.profile==='liste'&&R.profile==='zaman') fit*=0.7;
  /* Ayırt edici yuvası olmayan şablon (genel, proje) yapıdan anlaşılamaz: üst sınır */
  if(!t.profile||(!t.slots.some(s=>!GEN.has(s.t))&&!(t.profile==='liste'&&R.profile==='liste'))) fit=Math.min(fit,0.55);
  if(t.profile==='stok'&&R.profile!=='stok') fit*=0.4;
  if(t.profile!=='stok'&&R.profile==='stok') fit*=0.6;
  if(t.profile==='zaman'&&!R.date&&R.profile!=='stok') fit*=0.5;
  return {map,why,fit:Math.min(1,fit)};
}
function ozTplFit(t,map){
  const n=t.slots.filter(s=>map[s.k]).length,miss=t.slots.filter(s=>s.req&&!map[s.k]);
  return {ok:!miss.length,n,of:t.slots.length,miss};
}
/* Eşleştirmeden roller: mevcut çizim ve Excel yazımı aynı yapıyı kullanır */
function ozTplRoles(t,map){
  const A=ozRoles(),g=k=>{const c=map[k]?STATE.byName.get(map[k])||null:null;return c&&c.type==='category'&&ozNumVals(c)&&!['d1','d2','d3','status','item'].includes(k)?ozWrap(c):c},slot=k=>t.slots.find(s=>s.k===k);
  const used=new Set(Object.values(map).filter(Boolean));
  let profile=t.profile||A.profile;
  const R={...A,profile,tpl:t,notes:[],ratios:[],extra:[]};
  if(profile==='stok'){
    R.qty=g('qty');R.price=g('price');R.value=g('value');R.minL=g('thr')?ozWrap(g('thr')):null;R.move=g('move');R.expiry=g('expiry');R.item=g('item');
    const sn=g('snap');R.series=!!sn;R.date=sn;R.main=R.value||R.qty;R.agg='sum';R.target=null;
  }else{
    R.main=g('main');R.date=g('date');R.target=g('plan');
    const ms=slot('main');R.agg=R.main?(ms&&ms.agg)||(ozMeanLike(R.main)?'mean':'sum'):'count';
    if(profile==='zaman'&&!R.date) profile=R.profile='liste';
    R.series=false;R.qty=R.price=R.value=R.minL=R.move=R.expiry=null;
    t.slots.filter(s=>!['main','date','plan','d1','d2','d3','status'].includes(s.k)&&g(s.k)).slice(0,4).forEach(s=>{const c=g(s.k);R.extra.push({...c,agg:s.agg||(ozMeanLike(c)?'mean':'sum')})});
    (t.ratios||[]).forEach(q=>{const a=g(q.num),b=g(q.den);if(a&&b) R.ratios.push({l:LANG==='en'?q.en:q.l,num:a,den:b,pct:!!q.pct})});
    /* Oranın parçası olan ek ölçü kartta ayrıca gösterilmez */
    R.extra=R.extra.filter(c=>!R.ratios.some(q=>q.num.name===c.name&&q.pct));
  }
  const dims=['status','d1','d2','d3'].map(g).filter(Boolean);
  A.dims.forEach(c=>{if(dims.length<4&&!dims.includes(c)&&!used.has(c.name))dims.push(c)});
  R.dims=dims;
  R.second=R.extra[0]||null;
  return R;
}
/* ---------- Hafıza: sütun yapısına göre ---------- */
const ozTplSig=()=>'otopano.oztpl.'+STATE.columns.map(c=>c.name+':'+c.type).join('|');
function ozTplSave(){try{localStorage.setItem(ozTplSig(),JSON.stringify({tpl:OZ.tpl,map:OZ.map}))}catch(e){}}
function ozTplLoad(){try{const x=JSON.parse(localStorage.getItem(ozTplSig())||'null');if(x&&ozTplById(x.tpl)&&Object.values(x.map).every(n=>!n||STATE.byName.has(n)))return x}catch(e){}return null}
function ozTplForget(){try{localStorage.removeItem(ozTplSig())}catch(e){}}
/* Etkin roller: şablon seçiliyse şablondan, değilse otomatik */
function ozCurRoles(){
  if(OZ.mode===undefined){const s=ozTplLoad();if(s){OZ.mode='tpl';OZ.tpl=s.tpl;OZ.map=s.map;OZ.saved=1}else OZ.mode='auto'}
  if(OZ.mode==='tpl'&&OZ.tpl&&OZ.map&&!OZ.edit){const t=ozTplById(OZ.tpl);if(t&&ozTplFit(t,OZ.map).ok) return ozTplRoles(t,OZ.map)}
  return ozRoles();
}
/* ---------- Arayüz ---------- */
function ozModeBar(){
  const en=LANG==='en';
  const b=(m,txt)=>el('button',{type:'button',class:'oz-modeb'+(OZ.mode===m?' on':''),'aria-pressed':OZ.mode===m?'true':'false',text:txt,onclick:()=>{OZ.mode=m;OZ.edit=m==='tpl'&&!OZ.tpl;renderOzet()}});
  return el('div',{class:'oz-mode',role:'group','aria-label':en?'Design approach':'Tasarım yolu'},b('auto',en?'Design automatically':'Otomatik tasarla'),b('tpl',en?'Build from template':'Şablondan kur'));
}
function ozTplPicker(){
  const en=LANG==='en';
  const grid=el('div',{class:'oz-tgrid'});
  const all=(OZ_TPLS||[]).map(t=>{const a=ozTplAuto(t);return {t,a,f:ozTplFit(t,a.map)}});
  const ok=all.filter(x=>x.f.ok).sort((x,y)=>y.a.fit-x.a.fit),best=ok[0]&&(!ok[1]||ok[0].a.fit-ok[1].a.fit>=0.05)?ok[0]:null;
  all.sort((x,y)=>(y.f.ok-x.f.ok)||(y.a.fit-x.a.fit)).forEach(({t,a,f})=>{
    const pc=Math.round(a.fit*100),rec=best&&best.t===t;
    const st=f.ok?(en?`fit ${pc}% · ${f.n}/${f.of} slots`:`uyum %${pc} · ${f.n}/${f.of} yuva`)+(rec?(en?' · recommended':' · önerilen'):''):(en?'cannot build: no ':'kurulamaz: ')+f.miss.map(s=>ozSlotName(s).toLocaleLowerCase(en?'en':'tr')).join(', ')+(en?'':' yok');
    grid.append(el('button',{type:'button',class:'oz-tcard'+(f.ok?'':' off')+(OZ.tpl===t.id?' on':''),disabled:f.ok?null:'',onclick:()=>{OZ.tpl=t.id;OZ.map=a.map;OZ.why=a.why;OZ.edit=true;renderOzet()}},
      el('b',{text:ozTplName(t)}),el('span',{text:en?t.desc_en:t.desc}),el('em',{class:f.ok?'oz-fitok':'oz-fitno',text:st})));
  });
  return el('section',{class:'oz-sec'},el('h3',{text:en?'Choose a template':'Şablon seç'}),el('p',{class:'caption',text:en?'Each template has a fixed layout. The program fills its slots from the values in your data; you confirm on the next step.':'Her şablonun sabit bir düzeni var. Program yuvaları verinin değerlerine bakarak doldurur; bir sonraki adımda sen onaylarsın.'}),grid);
}
function ozTplMapper(){
  const en=LANG==='en',t=ozTplById(OZ.tpl);if(!t) return null;
  if(!OZ.why){const a=ozTplAuto(t);OZ.why=a.why;OZ.map={...a.map,...OZ.map}}
  const rows=t.slots.map(s=>{
    const opts=ozTplOptions(s);
    const sel=el('select',{'aria-label':ozSlotName(s),onchange:e=>{OZ.map[s.k]=e.target.value||null;OZ.why[s.k]=en?'chosen by you':'senin seçimin';renderOzet()}},
      el('option',{value:'',text:s.req?(en?'(choose)':'(seç)'):(en?'(none)':'(yok)')}),opts.map(c=>el('option',{value:c.name,text:c.name,selected:OZ.map[s.k]===c.name?'':null})));
    return el('tr',null,el('th',{scope:'row',text:ozSlotName(s)+(s.req?' *':'')}),el('td',null,sel),el('td',{class:'caption',text:OZ.map[s.k]?(OZ.why[s.k]||''):(s.req?(en?'required':'zorunlu'):'')}));
  });
  const f=ozTplFit(t,OZ.map);
  const apply=el('button',{type:'button',class:'btn main',text:en?'Apply':'Uygula',disabled:f.ok?null:'',onclick:()=>{OZ.edit=false;OZ.mode='tpl';ozTplSave();OZ.saved=0;renderOzet()}});
  const back=el('button',{type:'button',class:'btn line',text:en?'Other templates':'Başka şablon',onclick:()=>{OZ.tpl=null;OZ.why=null;OZ.edit=true;renderOzet()}});
  return el('section',{class:'oz-sec'},el('h3',{text:(en?'Match columns: ':'Sütunları eşleştir: ')+ozTplName(t)}),
    el('p',{class:'caption',text:en?'The program’s suggestion is preselected, with the reason. Change any slot from its list. * required.':'Programın önerisi seçili geliyor, yanında nedeni yazıyor. Yanlış olanı listeden değiştir. * zorunlu.'}),
    el('div',{class:'tw'},el('table',{class:'t oz-map'},el('tbody',null,rows))),
    el('div',{class:'fxactions'},apply,back),
    f.ok?null:el('p',{class:'finding',text:(en?'Missing: ':'Eksik: ')+f.miss.map(ozSlotName).join(', ')}));
}
function ozTplBanner(R){
  const en=LANG==='en',t=R.tpl;
  const parts=t.slots.filter(s=>OZ.map[s.k]).map(s=>`${ozSlotName(s).toLocaleLowerCase(en?'en':'tr')}: ${OZ.map[s.k]}`);
  return el('details',{class:'oz-roles'},el('summary',null,el('b',{text:(en?'Template: ':'Şablon: ')+ozTplName(t)+' · '}),parts.join(' · ')+'.',el('span',{class:'oz-fix',text:en?' Change matching':' Eşleştirmeyi değiştir'})),
    OZ.saved?el('p',{class:'caption',text:en?'This matching was saved for files with the same columns and applied automatically.':'Bu eşleştirme aynı sütunlu dosyalar için kaydedilmişti, kendiliğinden uygulandı.'}):null,
    el('div',{class:'fxactions'},el('button',{type:'button',class:'btn line',text:en?'Change matching':'Eşleştirmeyi değiştir',onclick:()=>{OZ.edit=true;OZ.why=null;renderOzet()}}),
      el('button',{type:'button',class:'btn line',text:en?'Forget saved matching':'Kayıtlı eşleştirmeyi unut',onclick:()=>{ozTplForget();OZ.saved=0;OZ.mode='auto';OZ.tpl=null;OZ.map=null;renderOzet()}})));
}
