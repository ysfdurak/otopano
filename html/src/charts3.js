'use strict';
/* XLMind karşılığı ve ek grafik, KPI ve harita türleri. charts2.js ile aynı kayıt defterine eklenir. */
const GEO_CACHE=new Map();
function geoMap(id){
  if(GEO_CACHE.has(id)) return GEO_CACHE.get(id);
  const m=MAPDATA.find(x=>x.id===id),idx=new Map();
  const regions=m.data.split('\n').map((line,i)=>{
    const k=line.indexOf('|'),names=line.slice(0,k).split('/');
    names.forEach(n=>idx.set(geoFold(n),i));
    const d=line.slice(k+1).split(',').map(r=>{
      let s='';
      for(let j=0;j<r.length;j+=4){s+=(j?'L':'M')+parseInt(r.substr(j,2),36)+' '+parseInt(r.substr(j+2,2),36)}
      return s+'Z';
    }).join('');
    return {name:names[0],d};
  });
  const o={id,label:m.label,w:m.w,h:m.h,regions,idx};
  GEO_CACHE.set(id,o);
  return o;
}
function geoFit(c,id){
  if(!c||c.type!=='category'||!c.counts) return false;
  const G=geoMap(id);let hit=0,n=0;
  for(const k of c.counts.keys()){n++;if(G.idx.has(geoFold(k)))hit++}
  return n>=2&&hit>=2&&hit/n>=.6;
}
function k2GeoMap(s,mask){
  const col=k2col(s.x),m=measureOf(s),agg=m?s.agg:'count',title=k2Title(s),G=geoMap(K2[s.k].map);
  const ents=[...groupBy(mask,col.values,m,agg).entries()].map(([k,a])=>({k,v:finish(a,agg),i:G.idx.get(geoFold(k))}));
  const by=new Map(ents.filter(e=>e.i!==undefined).map(e=>[e.i,e])),miss=ents.filter(e=>e.i===undefined).map(e=>e.k);
  if(!by.size) return {title,empty:true};
  const vals=[...by.values()].map(e=>e.v).filter(v=>typeof v==='number'),mn=enKucuk(vals),mx=enBuyuk(vals),P=pal(),ramp=P.ramp;
  const svg=svgEl('svg',{viewBox:`0 0 ${G.w} ${G.h}`,class:'k2svg k2geo',role:'img','aria-label':title});
  G.regions.forEach((r,i)=>{
    const e=by.get(i),fill=e&&typeof e.v==='number'?ramp[Math.min(ramp.length-1,Math.floor((mx>mn?(e.v-mn)/(mx-mn):.5)*ramp.length))]:P.grid;
    const pa=svgEl('path',{d:r.d,fill,stroke:P.surface,'stroke-width':1.2,'fill-rule':'evenodd'});
    if(s.id!==undefined&&e){htmlTip(s,pa,()=>({title:e.k,main:fmtVal(e.v,m)}));k2Click(s,pa,e.k,col,e.k,mask)}
    svg.append(pa);
  });
  const rows=[...by.values()].sort((a,b)=>(b.v||0)-(a.v||0));
  return htmlPanel(s,title,`En yüksek: ${rows[0].k} (${fmtVal(rows[0].v,m)}).`,svg,{
    legend:el('div',{class:'legend',style:'align-items:center'},el('span',{text:fmtCompact(mn,m)}),el('span',{style:'gap:1px'},ramp.map(h=>el('i',{style:`background:${h};width:18px;height:8px;border-radius:0`}))),el('span',{text:fmtCompact(mx,m)})),
    caption:miss.length?`${tt('Haritada bulunamayan','Not found on the map')}: ${miss.slice(0,5).join(', ')}${miss.length>5?tt(` ve ${miss.length-5} değer daha`,` and ${miss.length-5} more`):''}.`:null,
    table:tblOf([s.x,cap(measureName(s))],rows.map(e=>[e.k,fmtVal(e.v,m)])),
    xl:xlOf('bar',rows.slice(0,40).map(e=>e.k),s.x,m,[{name:cap(measureName(s)),values:rows.slice(0,40).map(e=>e.v)}])});
}
/* Cinsiyet sütunu */
const GEN_F=new Set(['kadin','k','female','f','bayan','kiz']),GEN_M=new Set(['erkek','e','male','m','bay']);
function isGender(c){
  if(!c||c.type!=='category'||!c.counts||c.uniq<2||c.uniq>3) return false;
  let hit=0,tot=0,long=false;
  for(const [k,n] of c.counts){const f=geoFold(k);tot+=n;if(GEN_F.has(f)||GEN_M.has(f)){hit+=n;if(f.length>1)long=true}}
  if(!tot||hit/tot<.9) return false;
  return long||/cinsiyet|gender|sex/.test(geoFold(c.name));
}
const genSide=k=>{const f=geoFold(k);return GEN_F.has(f)?'F':GEN_M.has(f)?'M':null};
function k2GenCount(s,mask){
  const c=k2col(s.x);let F=0,M=0;
  for(let i=0;i<STATE.N;i++){if(!mask[i]||c.values[i]===null)continue;const g=genSide(c.values[i]);if(g==='F')F++;else if(g==='M')M++}
  return {F,M,T:F+M};
}
function k2GenCard(s,mask){
  const {F,M,T}=k2GenCount(s,mask),title=k2Title(s);
  if(!T) return {title,empty:true};
  const P=pal(),node=el('div',{class:'kstrip'},kpiCard('Kadın',`${pctS(nf2.format(F/T*100))}`,`${fmtInt(F)} kişi`),kpiCard('Erkek',`${pctS(nf2.format(M/T*100))}`,`${fmtInt(M)} kişi`),kpiCard('Toplam',fmtInt(T)));
  const bar=el('div',{class:'gbar'},el('i',{style:`width:${F/T*100}%;background:${P.cat[1]}`}),el('i',{style:`width:${M/T*100}%;background:${P.cat[0]}`}));
  return htmlPanel(s,title,null,el('div',null,node,bar),{table:tblOf(['Cinsiyet','Kişi','Pay'],[['Kadın',fmtInt(F),`${pctS(nf2.format(F/T*100))}`],['Erkek',fmtInt(M),`${pctS(nf2.format(M/T*100))}`]])});
}
function k2GenPicto(s,mask){
  const {F,M,T}=k2GenCount(s,mask),title=k2Title(s);
  if(!T) return {title,empty:true};
  const P=pal(),nf=Math.round(F/T*10),svg=svgEl('svg',{viewBox:'0 0 300 90',class:'k2svg k2g',role:'img','aria-label':`${title}: 10 kişiden ${nf} kadın`});
  for(let i=0;i<10;i++){
    const x=15+i*30,col=i<nf?P.cat[1]:P.cat[0];
    svg.append(svgEl('circle',{cx:x,cy:18,r:9,fill:col}),svgEl('path',{d:`M${x-11} 82V40a11 11 0 0 1 22 0V82Z`,fill:col}));
  }
  return htmlPanel(s,title,`Her 10 kişiden ${nf} kadın, ${10-nf} erkek.`,svg,{table:tblOf(['Cinsiyet','Kişi'],[['Kadın',fmtInt(F)],['Erkek',fmtInt(M)]])});
}
function k2GenAge(s,mask,id){
  const c=k2col(s.x),a=k2col(s.y),title=k2Title(s),bins=new Map();
  for(let i=0;i<STATE.N;i++){
    if(!mask[i]||c.values[i]===null||a.values[i]===null)continue;
    const g=genSide(c.values[i]);if(!g)continue;
    const b=Math.floor(a.values[i]/10)*10;if(!bins.has(b))bins.set(b,{F:0,M:0});bins.get(b)[g]++;
  }
  if(!bins.size) return {title,empty:true};
  const keys=[...bins.keys()].sort((p,q)=>q-p),labels=keys.map(b=>`${b}-${b+9}`),P=pal(),fm=v=>fmtInt(Math.abs(v));
  return k2Canvas(s,id,title,null,'bar',labels,[barDs('Kadın',P.cat[1],keys.map(b=>-bins.get(b).F),{maxBarThickness:22}),barDs('Erkek',P.cat[0],keys.map(b=>bins.get(b).M),{maxBarThickness:22})],{fmt:fm,stacked:true,horizontal:true,legend:true,h:Math.max(220,keys.length*28+60),
    tip:ctx=>{const b=bins.get(keys[ctx.dataPoints[0].dataIndex]);return {title:labels[ctx.dataPoints[0].dataIndex],rows:[['Kadın',fmtInt(b.F)],['Erkek',fmtInt(b.M)]]}},
    table:tblOf(['Yaş','Kadın','Erkek'],keys.map((b,i)=>[labels[i],fmtInt(bins.get(b).F),fmtInt(bins.get(b).M)]))});
}
/* Yardımcılar */
const numsOf=(mask,c)=>{const o=[];for(let i=0;i<STATE.N;i++)if(mask[i]&&c.values[i]!==null&&typeof c.values[i]==='number')o.push(c.values[i]);return o};
const meanOf=a=>a.reduce((x,y)=>x+y,0)/a.length;
const stdOf=a=>{const m=meanOf(a);return a.length>1?Math.sqrt(a.reduce((x,y)=>x+(y-m)*(y-m),0)/(a.length-1)):0};
function pairs(s,mask,lim){
  const c=k2col(s.x),a=k2col(s.y),b=k2col(s.y2),ag2=b.agg||'sum',ga=groupBy(mask,c.values,a,s.agg),gb=groupBy(mask,c.values,b,ag2);
  return {c,a,b,rows:[...ga.entries()].map(([k,e])=>({k,x:finish(e,s.agg),y:gb.get(k)?finish(gb.get(k),ag2):null})).filter(r=>r.x!==null&&r.y!==null).sort((p,q)=>q.x-p.x).slice(0,lim||12)};
}
function k2Dot(s,mask,id){
  const r=k2CatChart(s,mask,id,'bar',{limit:15});if(r.empty||!r.c)return r;
  return k2Canvas(s,id,r.title,r.fin,'line',r.labels,[{label:cap(measureName(s)),data:r.data,showLine:false,pointRadius:7,pointHoverRadius:8,borderColor:r.P.cat[0],backgroundColor:r.P.cat[0]}],{m:r.c.m,horizontal:true,h:Math.max(220,r.labels.length*26+50),table:r.table,xl:r.xl,onClick:catClick(s,r.labels,r.c.col,mask)});
}
function k2Density(s,mask,id){
  const c=k2col(s.y),title=k2Title(s),v=numsOf(mask,c);
  if(v.length<5) return {title,finding:'En az 5 değer gerekir.',empty:true};
  const sd=stdOf(v),mn=enKucuk(v),mx=enBuyuk(v),h=1.06*(sd||1)*Math.pow(v.length,-.2),N=60,xs=[],ys=[],sm=v.length>4000?v.filter((_,i)=>i%Math.ceil(v.length/4000)===0):v;
  for(let i=0;i<N;i++){const x=mn+(mx-mn)*i/(N-1);xs.push(x);let d=0;sm.forEach(t=>{const u=(x-t)/h;d+=Math.exp(-.5*u*u)});ys.push(d/(sm.length*h*Math.sqrt(2*Math.PI)))}
  const k=ys.indexOf(enBuyuk(ys)),P=pal(),labels=xs.map(x=>fmtCompact(x,c));
  return k2Canvas(s,id,title,`En yoğun bölge yaklaşık ${fmtVal(xs[k],c)}.`,'line',labels,[lineDs('Yoğunluk',P.cat[0],ys,{fill:'origin',backgroundColor:P.cat[0]+'40'})],{fmt:v=>'',tip:ctx=>{const i=ctx.dataPoints[0].dataIndex;return {title:fmtVal(xs[i],c),rows:[['Yoğunluk',ys[i].toExponential(2)]]}},caption:'Eğri, histogramın düzleştirilmiş halidir.'});
}
function k2Gantt(s,mask,id){
  const c=k2col(s.x),a=k2col(s.x2),b=k2col(s.x3),title=k2Title(s),m=new Map();
  for(let i=0;i<STATE.N;i++){
    if(!mask[i]||c.values[i]===null||a.values[i]===null||b.values[i]===null)continue;
    const k=c.values[i],e=m.get(k)||{s:Infinity,e:-Infinity};e.s=Math.min(e.s,a.values[i]);e.e=Math.max(e.e,b.values[i]);m.set(k,e);
  }
  const rows=[...m.entries()].map(([k,e])=>({k,...e})).sort((p,q)=>p.s-q.s).slice(0,30);
  if(!rows.length) return {title,empty:true};
  const P=pal(),labels=rows.map(r=>r.k),fm=v=>fmtDate(v);
  return k2Canvas(s,id,title,`${fmtInt(rows.length)} iş, ${fmtDate(enKucuk(rows.map(r=>r.s)))} ile ${fmtDate(enBuyuk(rows.map(r=>r.e)))} arasında.`,'bar',labels,[{label:'Süre',data:rows.map(r=>[r.s,r.e]),backgroundColor:P.cat[0],hoverBackgroundColor:P.cat[0],maxBarThickness:18}],{h:Math.max(220,rows.length*26+50),
    scales:{x:axis({type:'linear',min:enKucuk(rows.map(r=>r.s)),max:enBuyuk(rows.map(r=>r.e)),ticks:{color:P.muted,font:{size:12},maxTicksLimit:6,callback:fm}}),y:noGrid(axis({ticks:{color:P.ink2,font:{size:12.5},autoSkip:false}}))},
    opt:o=>{o.indexAxis='y'},tip:ctx=>{const r=rows[ctx.dataPoints[0].dataIndex];return {title:r.k,rows:[['Başlangıç',fmtDate(r.s)],['Bitiş',fmtDate(r.e)],['Süre',`${fmtInt(Math.round((r.e-r.s)/DAY))} gün`]]}},
    table:tblOf([s.x,'Başlangıç','Bitiş','Gün'],rows.map(r=>[r.k,fmtDate(r.s),fmtDate(r.e),fmtInt(Math.round((r.e-r.s)/DAY))]))});
}
function k2Milestone(s,mask){
  const c=k2col(s.x),d=k2col(s.x2),title=k2Title(s),m=new Map();
  for(let i=0;i<STATE.N;i++){if(!mask[i]||c.values[i]===null||d.values[i]===null)continue;const v=d.values[i];if(!m.has(c.values[i])||m.get(c.values[i])>v)m.set(c.values[i],v)}
  const rows=[...m.entries()].map(([k,t])=>({k,t})).sort((a,b)=>a.t-b.t).slice(0,14);
  if(!rows.length) return {title,empty:true};
  const P=pal(),W=900,H=240,mn=rows[0].t,mx=rows[rows.length-1].t,X=t=>40+(mx>mn?(t-mn)/(mx-mn):.5)*(W-80),svg=svgEl('svg',{viewBox:`0 0 ${W} ${H}`,class:'k2svg',role:'img','aria-label':title});
  svg.append(svgEl('line',{x1:20,x2:W-20,y1:H/2,y2:H/2,stroke:P.muted,'stroke-width':2}));
  rows.forEach((r,i)=>{
    const x=40+i*(W-80)/Math.max(1,rows.length-1),up=i%2===0,y=up?H/2-46:H/2+46;
    svg.append(svgEl('line',{x1:x,x2:x,y1:H/2,y2:y,stroke:P.grid}),svgEl('circle',{cx:x,cy:H/2,r:6,fill:P.cat[0]}));
    const t1=svgEl('text',{x,y:up?y-20:y+16,'text-anchor':'middle','font-size':13,fill:'currentColor'});t1.textContent=r.k.length>18?r.k.slice(0,17)+'…':r.k;
    const t2=svgEl('text',{x,y:up?y-5:y+31,'text-anchor':'middle','font-size':11.5,fill:P.muted});t2.textContent=fmtDate(r.t);
    svg.append(t1,t2);
  });
  return htmlPanel(s,title,`Noktalar eşit aralıklı dizilir, tarih altında yazılıdır.`,svg,{table:tblOf([s.x,'İlk tarih'],rows.map(r=>[r.k,fmtDate(r.t)]))});
}
function goalOf(s,mask){
  const y=k2col(s.y),t=k2col(s.y2),v=overall(mask,y,s.agg),g=overall(mask,t,t.agg);
  return {y,t,v,g,r:g?v/g:null};
}
function k2Ring(s,mask){
  const {y,t,v,g,r}=goalOf(s,mask),title=k2Title(s);
  if(r===null||v===null) return {title,finding:'Hedef sütunu değer içermiyor.',empty:true};
  const P=pal(),C=2*Math.PI*70,svg=svgEl('svg',{viewBox:'0 0 200 200',class:'k2svg k2ring',role:'img','aria-label':`${title}: ${pctS(nf2.format(r*100))}`});
  svg.append(svgEl('circle',{cx:100,cy:100,r:70,fill:'none',stroke:P.grid,'stroke-width':20}));
  svg.append(svgEl('circle',{cx:100,cy:100,r:70,fill:'none',stroke:P.cat[0],'stroke-width':20,'stroke-dasharray':`${Math.min(1,Math.max(0,r))*C} ${C}`,transform:'rotate(-90 100 100)'}));
  const x=svgEl('text',{x:100,y:110,'text-anchor':'middle','font-size':30,'font-weight':700,fill:'currentColor'});x.textContent=`${pctS(nf2.format(r*100))}`;svg.append(x);
  return htmlPanel(s,title,`${fmtVal(v,y)} / hedef ${fmtVal(g,t)}.`,svg,{table:tblOf(['Ölçü','Değer'],[[s.y,fmtVal(v,y)],[s.y2,fmtVal(g,t)],['Oran',`${pctS(nf2.format(r*100))}`]])});
}
function k2Thermo(s,mask){
  const {y,t,v,g,r}=goalOf(s,mask),title=k2Title(s);
  if(r===null||v===null) return {title,finding:'Hedef sütunu değer içermiyor.',empty:true};
  const P=pal(),top=20,bot=210,mxr=Math.max(1.2,Math.min(2,r)),Y=f=>bot-(Math.max(0,Math.min(mxr,f))/mxr)*(bot-top),svg=svgEl('svg',{viewBox:'0 0 240 260',class:'k2svg k2ring',role:'img','aria-label':`${title}: ${pctS(nf2.format(r*100))}`});
  svg.append(svgEl('rect',{x:90,y:top,width:40,height:bot-top,rx:20,fill:P.grid}));
  svg.append(svgEl('rect',{x:90,y:Y(r),width:40,height:bot-Y(r),fill:P.cat[0]}),svgEl('circle',{cx:110,cy:225,r:28,fill:P.cat[0]}));
  svg.append(svgEl('line',{x1:80,x2:150,y1:Y(1),y2:Y(1),stroke:'currentColor','stroke-width':2}));
  const l=svgEl('text',{x:156,y:Y(1)+4,'font-size':13,fill:'currentColor'});l.textContent='Hedef';svg.append(l);
  const x=svgEl('text',{x:110,y:231,'text-anchor':'middle','font-size':15,'font-weight':700,fill:'#fff'});x.textContent=`${pctS(Math.round(r*100))}`;svg.append(x);
  return htmlPanel(s,title,`${fmtVal(v,y)} / hedef ${fmtVal(g,t)}.`,svg,{table:tblOf(['Ölçü','Değer'],[[s.y,fmtVal(v,y)],[s.y2,fmtVal(g,t)]])});
}
function k2Spectrum(s,mask){
  const c=catRows(s,mask,8),title=k2Title(s);
  if(!c.rows.length) return {title,empty:true};
  const P=pal(),tot=c.rows.reduce((a,r)=>a+Math.max(0,r.v||0),0);
  if(!tot) return {title,empty:true};
  const node=el('div',{class:'gbar big'},c.rows.map((r,i)=>{const n=el('i',{style:`width:${Math.max(0,r.v)/tot*100}%;background:${r.other?P.gray:P.cat[i%P.cat.length]}`});if(s.id!==undefined)htmlTip(s,n,()=>({title:r.k,main:fmtVal(r.v,c.m),rows:[['Pay',`${pctS(nf2.format(r.v/tot*100))}`]]}));return n}));
  return htmlPanel(s,title,`En büyük pay: ${c.rows[0].k} (${pctS(nf2.format(c.rows[0].v/tot*100))}).`,node,{legend:legendRow(c.rows.map((r,i)=>[r.k,r.other?P.gray:P.cat[i%P.cat.length]]),true),table:tblOf([s.x,cap(measureName(s)),'Pay'],c.rows.map(r=>[r.k,fmtVal(r.v,c.m),`${pctS(nf2.format(r.v/tot*100))}`]))});
}
function k2DeltaWf(s,mask,id){
  const {a,b,rows}=pairs(s,mask,10),title=k2Title(s);
  if(!rows.length) return {title,empty:true};
  const d=rows.map(r=>({k:r.k,d:r.x-r.y})).sort((p,q)=>q.d-p.d),st=rows.reduce((t,r)=>t+r.y,0),en=rows.reduce((t,r)=>t+r.x,0),P=pal();
  let run=st,lo=Math.min(st,en),hi=Math.max(st,en);const steps=[];
  d.forEach(r=>{steps.push([run,run+r.d]);run+=r.d;lo=Math.min(lo,run);hi=Math.max(hi,run)});
  const base=lo-(hi-lo)*.25,bars=[[base,st],...steps,[base,en]],labels=[s.y2,...d.map(r=>r.k),s.y],colors=[P.gray,...d.map(r=>r.d>=0?P.cat[0]:P.cat[1]),P.gray];
  return k2Canvas(s,id,title,`Toplam fark: ${fmtVal(en-st,a)}. En büyük ${fmtInt(rows.length)} kategori hesaba katıldı.`,'bar',labels,[{label:'Fark',data:bars,backgroundColor:colors,hoverBackgroundColor:colors,maxBarThickness:48}],{m:a,zero:false,tip:ctx=>{const i=ctx.dataPoints[0].dataIndex,x=bars[i];return {title:labels[i],main:i===0||i===bars.length-1?fmtVal(x[1],a):fmtVal(x[1]-x[0],a),rows:i===0||i===bars.length-1?[]:[['Sonrası',fmtVal(x[1],a)]]}},caption:'Farklar görünsün diye eksen sıfırdan başlamaz.',table:tblOf([s.x,s.y,s.y2,'Fark'],rows.map(r=>[r.k,fmtVal(r.x,a),fmtVal(r.y,b),fmtVal(r.x-r.y,a)])),xl:xlOf('column',labels,s.x,a,[{name:'Son değer',values:bars.map(x=>x[1])}])});
}
function k2Arrow(s,mask){
  const {a,b,rows}=pairs(s,mask,12),title=k2Title(s);
  if(!rows.length) return {title,empty:true};
  const P=pal(),hi0=enBuyuk(rows.flatMap(r=>[r.x,r.y])),lo0=enKucuk(rows.flatMap(r=>[r.x,r.y])),pad=(hi0-lo0)*.05||1,mx=hi0+pad,mn=lo0-pad,X=v=>170+(v-mn)/((mx-mn)||1)*600,H=rows.length*30+20,svg=svgEl('svg',{viewBox:`0 0 860 ${H}`,class:'k2svg',role:'img','aria-label':title});
  rows.forEach((r,i)=>{
    const y=20+i*30,up=r.x>=r.y,col=up?P.cat[0]:P.cat[1],x1=X(r.y),x2=X(r.x),dir=x2>=x1?1:-1;
    const t=svgEl('text',{x:160,y:y+4,'text-anchor':'end','font-size':13,fill:'currentColor'});t.textContent=r.k.length>22?r.k.slice(0,21)+'…':r.k;
    const g=svgEl('g');g.append(svgEl('line',{x1,x2:x2-dir*6,y1:y,y2:y,stroke:col,'stroke-width':2.5}),svgEl('path',{d:`M${x2} ${y}l${-dir*9} -5v10z`,fill:col}),svgEl('circle',{cx:x1,cy:y,r:3.5,fill:P.muted}));
    const v=svgEl('text',{x:Math.max(x1,x2)+10,y:y+4,'font-size':12,fill:P.muted});v.textContent=fmtCompact(r.x,a);
    if(s.id!==undefined) htmlTip(s,g,()=>({title:r.k,rows:[[s.y2,fmtVal(r.y,b)],[s.y,fmtVal(r.x,a)],['Fark',fmtVal(r.x-r.y,a)]]}));
    svg.append(t,g,v);
  });
  return htmlPanel(s,title,`Ok ${s.y2} değerinden ${s.y} değerine gider.`,svg,{table:tblOf([s.x,s.y2,s.y,'Fark'],rows.map(r=>[r.k,fmtVal(r.y,b),fmtVal(r.x,a),fmtVal(r.x-r.y,a)]))});
}
function k2StepDelta(s,mask,id){
  return k2Time(s,mask,id,(t,title)=>{
    const P=pal(),v=t.vals.map(x=>x||0),bars=v.map((x,i)=>i?[v[i-1],x]:[0,x]),colors=v.map((x,i)=>i===0?P.gray:x>=v[i-1]?P.cat[0]:P.cat[1]);
    return k2Canvas(s,id,title,'Her çubuk önceki dönemden bu döneme geçişi gösterir.','bar',t.labels,[{label:'Geçiş',data:bars,backgroundColor:colors,hoverBackgroundColor:colors,maxBarThickness:36}],{m:t.m,zero:false,tip:ctx=>{const i=ctx.dataPoints[0].dataIndex;return {title:t.labels[i],main:fmtVal(v[i],t.m),rows:i?[['Fark',fmtVal(v[i]-v[i-1],t.m)]]:[]}},table:tblOf(['Dönem','Değer','Fark'],t.labels.map((l,i)=>[l,fmtVal(v[i],t.m),i?fmtVal(v[i]-v[i-1],t.m):''])),xl:xlOf('column',t.labels,'Dönem',t.m,[{name:'Değer',values:v}])});
  });
}
function k2Marimekko(s,mask){
  const d=crossData(s,mask,8,5),title=k2Title(s);
  if(!d.labels.length) return {title,empty:true};
  const tot=d.labels.map((_,i)=>d.series.reduce((a,x)=>a+Math.max(0,x.data[i]||0),0)),T=tot.reduce((a,b)=>a+b,0);
  if(!T) return {title,empty:true};
  const P=pal(),W=900,H=340,svg=svgEl('svg',{viewBox:`0 0 ${W} ${H}`,class:'k2svg',role:'img','aria-label':title});let x=0;
  d.labels.forEach((l,i)=>{
    const w=tot[i]/T*W;let y=0;
    d.series.forEach(ser=>{
      const v=Math.max(0,ser.data[i]||0);if(!v||!tot[i])return;
      const h=v/tot[i]*(H-22),r=svgEl('rect',{x:x+1,y:y+1,width:Math.max(0,w-2),height:Math.max(0,h-2),fill:ser.color});
      if(s.id!==undefined) htmlTip(s,r,()=>({title:`${l}, ${ser.k}`,main:fmtVal(v,d.m),rows:[[`${l} içinde`,`${pctS(nf2.format(v/tot[i]*100))}`],['Toplamda',`${pctS(nf2.format(v/T*100))}`]]}));
      svg.append(r);y+=h;
    });
    const t=svgEl('text',{x:x+w/2,y:H-6,'text-anchor':'middle','font-size':12,fill:'currentColor'});t.textContent=w>50?(l.length>Math.floor(w/8)?l.slice(0,Math.floor(w/8)-1)+'…':l):'';svg.append(t);
    x+=w;
  });
  return htmlPanel(s,title,`Sütun genişliği ${s.x} toplamını, yükseklik içindeki payları gösterir.`,svg,{legend:legendRow(d.series.map(x=>[x.k,x.color]),true),table:tblOf([s.x,...d.series.map(x=>x.k)],d.labels.map((l,i)=>[l,...d.series.map(x=>fmtVal(x.data[i],d.m))]))});
}
function k2VarWidth(s,mask){
  const {a,b,rows}=pairs(s,mask,12),title=k2Title(s),rs=rows.filter(r=>r.x>0&&r.y>0);
  if(!rs.length) return {title,finding:'Pozitif değer yok.',empty:true};
  const P=pal(),W=900,H=320,T=rs.reduce((t,r)=>t+r.y,0),mx=enBuyuk(rs.map(r=>r.x)),svg=svgEl('svg',{viewBox:`0 0 ${W} ${H}`,class:'k2svg',role:'img','aria-label':title});let x=0;
  rs.forEach((r,i)=>{
    const w=r.y/T*W,h=r.x/mx*(H-30),o=svgEl('rect',{x:x+1,y:H-22-h,width:Math.max(0,w-2),height:h,fill:P.cat[i%P.cat.length]});
    if(s.id!==undefined) htmlTip(s,o,()=>({title:r.k,rows:[[s.y,fmtVal(r.x,a)],[s.y2,fmtVal(r.y,b)]]}));
    const t=svgEl('text',{x:x+w/2,y:H-6,'text-anchor':'middle','font-size':12,fill:'currentColor'});t.textContent=w>50?(r.k.length>Math.floor(w/8)?r.k.slice(0,Math.floor(w/8)-1)+'…':r.k):'';
    svg.append(o,t);x+=w;
  });
  return htmlPanel(s,title,`Yükseklik ${s.y}, genişlik ${s.y2} değerini gösterir.`,svg,{table:tblOf([s.x,s.y,s.y2],rs.map(r=>[r.k,fmtVal(r.x,a),fmtVal(r.y,b)]))});
}
function k2Butterfly(s,mask,id){
  const {a,b,rows}=pairs(s,mask,14),title=k2Title(s);
  if(!rows.length) return {title,empty:true};
  const P=pal(),labels=rows.map(r=>r.k),fm=v=>fmtCompact(Math.abs(v),a);
  return k2Canvas(s,id,title,null,'bar',labels,[barDs(s.y2,P.cat[1],rows.map(r=>-Math.abs(r.y)),{maxBarThickness:20}),barDs(s.y,P.cat[0],rows.map(r=>Math.abs(r.x)),{maxBarThickness:20})],{fmt:fm,stacked:true,horizontal:true,legend:true,h:Math.max(220,rows.length*26+60),
    tip:ctx=>{const r=rows[ctx.dataPoints[0].dataIndex];return {title:r.k,rows:[[s.y,fmtVal(r.x,a)],[s.y2,fmtVal(r.y,b)]]}},table:tblOf([s.x,s.y,s.y2],rows.map(r=>[r.k,fmtVal(r.x,a),fmtVal(r.y,b)])),xl:xlOf('bar',labels,s.x,a,[{name:s.y,values:rows.map(r=>r.x)},{name:s.y2,values:rows.map(r=>r.y)}])});
}
function k2TargetActual(s,mask,id){
  const {a,b,rows}=pairs(s,mask,12),title=k2Title(s);
  if(!rows.length) return {title,empty:true};
  const P=pal(),labels=rows.map(r=>r.k);
  return k2Canvas(s,id,title,null,'bar',labels,[barDs(s.y,P.cat[0],rows.map(r=>r.x)),barDs(s.y2,P.gray,rows.map(r=>r.y))],{m:a,legend:true,tip:ctx=>{const r=rows[ctx.dataPoints[0].dataIndex];return {title:r.k,rows:[[s.y,fmtVal(r.x,a)],[s.y2,fmtVal(r.y,b)],['Gerçekleşme',r.y?`${pctS(nf2.format(r.x/r.y*100))}`:'—']]}},table:tblOf([s.x,s.y,s.y2,'Gerçekleşme'],rows.map(r=>[r.k,fmtVal(r.x,a),fmtVal(r.y,b),r.y?`${pctS(nf2.format(r.x/r.y*100))}`:''])),xl:xlOf('column',labels,s.x,a,[{name:s.y,values:rows.map(r=>r.x)},{name:s.y2,values:rows.map(r=>r.y)}])});
}
function pearsonR(a,b){
  let n=0,sa=0,sb=0,saa=0,sbb=0,sab=0;
  for(let i=0;i<a.length;i++){const x=a[i],y=b[i];if(typeof x!=='number'||typeof y!=='number')continue;n++;sa+=x;sb+=y;saa+=x*x;sbb+=y*y;sab+=x*y}
  const d=Math.sqrt((n*saa-sa*sa)*(n*sbb-sb*sb));
  return n>2&&d?(n*sab-sa*sb)/d:null;
}
function k2Corr(s,mask){
  const cols=STATE.columns.filter(c=>c.type==='number'&&c.uniq>1).slice(0,10),title=k2Title(s);
  if(cols.length<2) return {title,empty:true};
  const vals=cols.map(c=>{const o=[];for(let i=0;i<STATE.N;i++)if(mask[i])o.push(c.values[i]);return o});
  const M=cols.map((_,i)=>cols.map((_,j)=>i===j?1:pearsonR(vals[i],vals[j])));
  const P=pal(),bg=r=>{if(r===null)return 'transparent';const t=Math.abs(r);const c=r>=0?P.cat[0]:P.cat[1];return c+Math.round(t*200).toString(16).padStart(2,'0')};
  let best=null;M.forEach((row,i)=>row.forEach((r,j)=>{if(j>i&&r!==null&&(!best||Math.abs(r)>Math.abs(best.r)))best={a:cols[i].name,b:cols[j].name,r}}));
  const tb=el('table',{class:'t corr'},el('thead',null,el('tr',null,el('th',{text:''}),cols.map(c=>el('th',{class:'n',text:c.name})))),el('tbody',null,cols.map((c,i)=>el('tr',null,el('th',{text:c.name}),M[i].map(r=>el('td',{class:'n',style:`background:${bg(r)}`,text:r===null?'':r.toLocaleString('tr-TR',{maximumFractionDigits:2,minimumFractionDigits:2})}))))));
  return htmlPanel(s,title,best?`En güçlü ilişki: ${best.a} ve ${best.b} (${best.r.toLocaleString('tr-TR',{maximumFractionDigits:2})}). İlişki neden sonuç göstermez.`:null,el('div',{class:'tw'},tb));
}
function linFit(ys){
  const pts=ys.map((y,i)=>[i,y]).filter(p=>typeof p[1]==='number'),n=pts.length;
  if(n<3) return null;
  const mx=meanOf(pts.map(p=>p[0])),my=meanOf(pts.map(p=>p[1]));let sxx=0,sxy=0,syy=0;
  pts.forEach(([x,y])=>{sxx+=(x-mx)*(x-mx);sxy+=(x-mx)*(y-my);syy+=(y-my)*(y-my)});
  const b=sxx?sxy/sxx:0,a=my-b*mx,sse=pts.reduce((t,[x,y])=>t+Math.pow(y-(a+b*x),2),0),se=Math.sqrt(sse/Math.max(1,n-2));
  return {a,b,se,n,mx,sxx,r2:syy?1-sse/syy:0};
}
function k2Forecast(s,mask,id){
  return k2Time(s,mask,id,(t,title)=>{
    const f=linFit(t.vals);
    if(!f) return {title,finding:'Tahmin için en az 3 dönem gerekir.',empty:true};
    const H=6,N=t.vals.length,labels=[...t.labels,...Array.from({length:H},(_,i)=>`+${i+1}`)],P=pal();
    const mid=[],lo=[],hi=[];
    for(let i=0;i<N+H;i++){
      if(i<N-1){mid.push(null);lo.push(null);hi.push(null);continue}
      const y=f.a+f.b*i,w=1.96*f.se*Math.sqrt(1+1/f.n+Math.pow(i-f.mx,2)/(f.sxx||1));
      mid.push(i===N-1?t.vals[N-1]:y);lo.push(i===N-1?t.vals[N-1]:y-w);hi.push(i===N-1?t.vals[N-1]:y+w);
    }
    return k2Canvas(s,id,title,`Doğrusal eğilim varsayımıyla kaba tahmin, kesin sonuç değildir. Bölge yaklaşık %95 aralıktır.`,'line',labels,[
      lineDs('Gerçekleşen',P.cat[0],[...t.vals,...Array(H).fill(null)]),
      lineDs('Tahmin',P.cat[0],mid,{borderDash:[6,4]}),
      lineDs('Üst sınır',P.grid,hi,{fill:'+1',backgroundColor:P.cat[0]+'25',borderWidth:0}),
      lineDs('Alt sınır',P.grid,lo,{borderWidth:0})],{m:t.m,zero:false,tip:ctx=>{const i=ctx.dataPoints[0].dataIndex;return {title:labels[i],rows:i<N?[['Gerçekleşen',fmtVal(t.vals[i],t.m)]]:[['Tahmin',fmtVal(mid[i],t.m)],['Aralık',`${fmtCompact(lo[i],t.m)} - ${fmtCompact(hi[i],t.m)}`]]}},
      table:tblOf(['Dönem','Gerçekleşen','Tahmin','Alt','Üst'],labels.map((l,i)=>[l,i<N?fmtVal(t.vals[i],t.m):'',mid[i]!==null&&i>=N?fmtVal(mid[i],t.m):'',lo[i]!==null&&i>=N?fmtVal(lo[i],t.m):'',hi[i]!==null&&i>=N?fmtVal(hi[i],t.m):''])),xl:xlOf('line',labels,'Dönem',t.m,[{name:'Gerçekleşen',values:[...t.vals,...Array(H).fill(null)]},{name:'Tahmin',values:mid}])});
  });
}
function k2Bottleneck(s,mask,id){
  const r=k2CatChart(s,mask,id,'bar',{limit:12});if(r.empty||!r.c)return r;
  const P=r.P,mx=enBuyuk(r.data),colors=r.data.map(v=>v===mx?P.cat[1]:P.cat[0]);
  return k2Canvas(s,id,r.title,`Darboğaz: ${r.labels[r.data.indexOf(mx)]} (${fmtVal(mx,r.c.m)}).`,'bar',r.labels,[{label:cap(measureName(s)),data:r.data,backgroundColor:colors,hoverBackgroundColor:colors,maxBarThickness:26}],{m:r.c.m,horizontal:true,h:Math.max(220,r.labels.length*30+50),table:r.table,xl:r.xl,onClick:catClick(s,r.labels,r.c.col,mask)});
}
/* Ek türler */
function k2Bump(s,mask,id){
  const o=k2Split(s,mask),title=k2Title(s);
  if(!o||o.labels.length<2) return {title,empty:true};
  const take=Math.min(12,o.labels.length),st=o.labels.length-take,labels=o.labels.slice(st),ser=o.series.filter(x=>x.k!=='Diğer');
  const rank=labels.map((_,i)=>{const a=ser.map((x,j)=>[x.data[st+i]||0,j]).sort((p,q)=>q[0]-p[0]);const m={};a.forEach(([,j],r)=>{m[j]=r+1});return m});
  const ds=ser.map((x,j)=>lineDs(x.k,x.color,rank.map(m=>m[j]),{pointRadius:4,borderWidth:2.5}));
  return k2Canvas(s,id,title,'En üst sıra en yüksek değerdir.','line',labels,ds,{legend:true,fmt:v=>v,scales:{x:noGrid(axis({ticks:{color:pal().muted,font:{size:12},maxRotation:0,autoSkip:true}})),y:axis({reverse:true,min:1,max:ser.length,ticks:{stepSize:1,color:pal().muted,font:{size:12}}})},table:tblOf(['Dönem',...ser.map(x=>x.k)],labels.map((l,i)=>[l,...ser.map((_,j)=>String(rank[i][j]))]))});
}
function k2SmallMult(s,mask){
  const o=k2Split(s,mask),title=k2Title(s);
  if(!o) return {title,empty:true};
  const node=el('div',{class:'kstrip smult'},o.series.map(x=>{const v=x.data.filter(n=>n!==null),t=v.reduce((a,b)=>a+b,0);return el('div',{class:'kcard'},el('div',{class:'kl',text:x.k}),el('div',{class:'ks',text:fmtVal(t,o.m)}),spark(x.data.slice(-36)))}));
  return htmlPanel(s,title,null,node,{table:tblOf(['Dönem',...o.series.map(x=>x.k)],o.labels.map((l,i)=>[l,...o.series.map(x=>fmtVal(x.data[i],o.m))]))});
}
function k2Control(s,mask,id){
  return k2Time(s,mask,id,(t,title)=>{
    const v=t.vals.filter(x=>x!==null);
    if(v.length<5) return {title,finding:'En az 5 dönem gerekir.',empty:true};
    const m=meanOf(v),sd=stdOf(v),up=m+3*sd,lo=m-3*sd,P=pal(),n=t.vals.length,out=t.vals.filter(x=>x!==null&&(x>up||x<lo)).length;
    return k2Canvas(s,id,title,out?`${out} dönem kontrol sınırı dışında.`:'Bütün dönemler kontrol sınırları içinde.','line',t.labels,[lineDs(cap(measureName(s)),P.cat[0],t.vals,{pointRadius:3}),lineDs('Ortalama',P.gray,Array(n).fill(m)),lineDs('Üst sınır',P.cat[1],Array(n).fill(up),{borderDash:[5,4],borderWidth:1.5}),lineDs('Alt sınır',P.cat[1],Array(n).fill(lo),{borderDash:[5,4],borderWidth:1.5})],{m:t.m,zero:false,legend:true,table:tblOf(['Dönem','Değer','Ortalama','Üst','Alt'],t.labels.map((l,i)=>[l,fmtVal(t.vals[i],t.m),fmtVal(m,t.m),fmtVal(up,t.m),fmtVal(lo,t.m)])),xl:xlOf('line',t.labels,'Dönem',t.m,[{name:'Değer',values:t.vals},{name:'Ortalama',values:Array(n).fill(m)}])});
  });
}
function k2RegScatter(s,mask,id){
  const a=k2col(s.x),b=k2col(s.y),title=k2Title(s),pts=[];
  for(let i=0;i<STATE.N;i++)if(mask[i]&&typeof a.values[i]==='number'&&typeof b.values[i]==='number')pts.push({x:a.values[i],y:b.values[i]});
  if(pts.length<3) return {title,empty:true};
  const mx=meanOf(pts.map(p=>p.x)),my=meanOf(pts.map(p=>p.y));let sxx=0,sxy=0,syy=0;pts.forEach(p=>{sxx+=(p.x-mx)**2;sxy+=(p.x-mx)*(p.y-my);syy+=(p.y-my)**2});
  const k=sxx?sxy/sxx:0,c=my-k*mx,r2=sxx&&syy?sxy*sxy/(sxx*syy):0,x0=enKucuk(pts.map(p=>p.x)),x1=enBuyuk(pts.map(p=>p.x)),P=pal(),sm=pts.length>1500?pts.filter((_,i)=>i%Math.ceil(pts.length/1500)===0):pts;
  return k2Canvas(s,id,title,`${tt('Eğilim','Trend')}: ${s.y} ≈ ${fmtCompact(k,b)} × ${s.x} + ${fmtCompact(c,b)}. R² = ${r2.toLocaleString(I18N_LOC(),{maximumFractionDigits:2})}. ${tt('İlişki neden sonuç göstermez.','A relationship does not show cause and effect.')}`,'scatter',null,[{label:s.y,data:sm,pointRadius:2.5,backgroundColor:P.cat[0]+'99',borderColor:P.cat[0]},{label:'Eğilim',data:[{x:x0,y:c+k*x0},{x:x1,y:c+k*x1}],showLine:true,pointRadius:0,borderColor:P.cat[1],borderWidth:2}],{interaction:{mode:'nearest',intersect:false},legend:true,
    scales:{x:axis({type:'linear',title:{display:true,text:s.x,color:P.ink2},ticks:{color:P.muted,callback:v=>fmtCompact(v,a)}}),y:axis({title:{display:true,text:s.y,color:P.ink2},ticks:{color:P.muted,callback:v=>fmtCompact(v,b)}})},tip:ctx=>{const p=ctx.dataPoints[0];return {title,rows:[[s.x,fmtVal(p.parsed.x,a)],[s.y,fmtVal(p.parsed.y,b)]]}},xl:{kind:'scatter',series:[{name:s.y,points:sm}],xName:s.x,yName:s.y,xFmt:excelFmtFor(a),yFmt:excelFmtFor(b)}});
}
function k2Ecdf(s,mask,id){
  const c=k2col(s.y),title=k2Title(s),v=numsOf(mask,c).sort((a,b)=>a-b);
  if(v.length<3) return {title,empty:true};
  const N=Math.min(120,v.length),pts=Array.from({length:N},(_,i)=>{const k=Math.round(i*(v.length-1)/(N-1));return {x:v[k],y:(k+1)/v.length*100}}),P=pal(),q=p=>v[Math.floor((v.length-1)*p)];
  return k2Canvas(s,id,title,`Değerlerin yarısı ${fmtVal(q(.5),c)} ve altında, %90'ı ${fmtVal(q(.9),c)} ve altında.`,'scatter',null,[{label:'Kümülatif %',data:pts,showLine:true,pointRadius:0,borderColor:P.cat[0],borderWidth:2}],{interaction:{mode:'nearest',intersect:false},scales:{x:axis({type:'linear',ticks:{color:P.muted,callback:v=>fmtCompact(v,c)}}),y:axis({min:0,max:100,ticks:{color:P.muted,callback:v=>`${pctS(v)}`}})},tip:ctx=>{const p=ctx.dataPoints[0];return {title:fmtVal(p.parsed.x,c),rows:[['Altında kalan',`${pctS(nf2.format(p.parsed.y))}`]]}}});
}
function k2Season(s,mask){
  const dc=k2col(s.x),m=measureOf(s),agg=m?s.agg:'count',title=k2Title(s),by=new Map();
  for(let i=0;i<STATE.N;i++){if(!mask[i]||dc.values[i]===null)continue;const d=new Date(dc.values[i]),y=d.getUTCFullYear();if(!by.has(y))by.set(y,Array.from({length:12},()=>newAcc()));addAcc(by.get(y)[d.getUTCMonth()],m?m.values[i]:null,agg)}
  if(!by.size) return {title,empty:true};
  const years=[...by.keys()].sort(),grid=years.map(y=>by.get(y).map(a=>a.rows?finish(a,agg):null)),all=grid.flat().filter(v=>v!==null),mn=enKucuk(all),mx=enBuyuk(all),ramp=pal().ramp,col=v=>{if(v===null)return '';const k=Math.min(ramp.length-1,Math.floor((mx>mn?(v-mn)/(mx-mn):.5)*ramp.length));return `background:${ramp[k]};color:${k>ramp.length/2?'#fff':'inherit'}`};
  const tb=el('table',{class:'t corr'},el('thead',null,el('tr',null,el('th',{text:'Yıl'}),TR_MONTH_NAMES.map(n=>el('th',{class:'n',text:n.slice(0,3)})))),el('tbody',null,years.map((y,i)=>el('tr',null,el('th',{text:String(y)}),grid[i].map(v=>el('td',{class:'n',style:col(v),text:v===null?'':fmtCompact(v,m)}))))));
  const monthAvg=TR_MONTH_NAMES.map((_,j)=>{const v=grid.map(r=>r[j]).filter(x=>x!==null);return v.length?meanOf(v):null}),bm=monthAvg.indexOf(enBuyuk(monthAvg.filter(x=>x!==null)));
  return htmlPanel(s,title,`Ortalamada en yüksek ay: ${TR_MONTH_NAMES[bm]}.`,el('div',{class:'tw'},tb));
}
function k2Roll12(s,mask,id){
  return k2Time(s,mask,id,(t,title)=>{
    if(t.vals.length<13) return {title,finding:'En az 13 dönem gerekir.',empty:true};
    const r=t.vals.map((_,i)=>i<11?null:t.vals.slice(i-11,i+1).reduce((a,b)=>a+(b||0),0)),P=pal(),last=r[r.length-1],prev=r[r.length-13];
    return k2Canvas(s,id,title,prev?`Son 12 dönem: ${fmtVal(last,t.m)}, bir yıl önceye göre ${last>=prev?'+':'-'}${pctS(nf2.format(Math.abs(last/prev-1)*100))}.`:`Son 12 dönem: ${fmtVal(last,t.m)}.`,'line',t.labels,[lineDs('12 dönem toplamı',P.cat[0],r)],{m:t.m,zero:false,table:tblOf(['Dönem','Değer','12 dönem toplamı'],t.labels.map((l,i)=>[l,fmtVal(t.vals[i],t.m),fmtVal(r[i],t.m)])),xl:xlOf('line',t.labels,'Dönem',t.m,[{name:'12 dönem toplamı',values:r}])});
  });
}
/* KPI eklemeleri */
function miniBars(vals){
  const v=vals.map(x=>x||0),mx=Math.max(enBuyuk(v.map(Math.abs)),1),P=pal(),svg=svgEl('svg',{viewBox:`0 0 ${v.length*10} 40`,preserveAspectRatio:'none',class:'kmini','aria-hidden':'true'});
  v.forEach((x,i)=>{const h=Math.max(1,Math.abs(x)/mx*38);svg.append(svgEl('rect',{x:i*10+1,y:40-h,width:8,height:h,fill:i===v.length-1?P.cat[0]:P.cat[0]+'88'}))});
  return svg;
}
function kpiTrend(s,mask){
  const y=k2col(s.y),T=dateColumn();
  if(!T||T.uniq<2) return null;
  const ts=timeSeries(mask,T,y,s.agg,'auto');
  return ts?seriesValues(ts,ts.groups,s.agg):null;
}
function k2KpiMore(s,mask,mode){
  const y=k2col(s.y),title=k2Title(s),lbl=`${AGG_LABEL[s.agg]} ${y.name}`,v=overall(mask,y,s.agg);
  if(mode==='ring'||mode==='seg'||mode==='duo'){
    const {t,g,r}=goalOf(s,mask),P=pal();
    if(mode==='ring'){
      const C=2*Math.PI*30,svg=svgEl('svg',{viewBox:'0 0 80 80',class:'kringi','aria-hidden':'true'});
      svg.append(svgEl('circle',{cx:40,cy:40,r:30,fill:'none',stroke:P.grid,'stroke-width':10}),svgEl('circle',{cx:40,cy:40,r:30,fill:'none',stroke:P.cat[0],'stroke-width':10,'stroke-dasharray':`${Math.min(1,Math.max(0,r||0))*C} ${C}`,transform:'rotate(-90 40 40)'}));
      return htmlPanel(s,title,null,el('div',{class:'krow'},svg,kpiCard(lbl,r===null?'—':`${pctS(nf2.format(r*100))}`,`${fmtCompact(v,y)} / ${fmtCompact(g,t)}`)),{table:tblOf(['Ölçü','Değer'],[[s.y,fmtVal(v,y)],[s.y2,fmtVal(g,t)]])});
    }
    if(mode==='seg'){
      const seg=5,done=Math.max(0,Math.min(seg,Math.floor((r||0)*seg))),bar=el('div',{class:'ksegs'},Array.from({length:seg},(_,i)=>el('i',{style:`background:${i<done?P.cat[0]:P.grid}`})));
      return htmlPanel(s,title,null,kpiCard(lbl,fmtCompact(v,y),`Hedef ${fmtCompact(g,t)}, ${seg} bölümden ${done} tamam (${pctS(nf2.format((r||0)*100))})`,bar),{table:tblOf(['Ölçü','Değer'],[[s.y,fmtVal(v,y)],[s.y2,fmtVal(g,t)]])});
    }
    return htmlPanel(s,title,null,el('div',{class:'kstrip'},kpiCard(`${AGG_LABEL[s.agg]} ${s.y}`,fmtCompact(v,y)),kpiCard(`${AGG_LABEL[t.agg]} ${s.y2}`,fmtCompact(g,t)),kpiCard('Fark',fmtCompact(v-g,y),g?`${pctS(nf2.format((v/g-1)*100))}`:null)),{table:tblOf(['Ölçü','Değer'],[[s.y,fmtVal(v,y)],[s.y2,fmtVal(g,t)],['Fark',fmtVal(v-g,y)]])});
  }
  const tr=kpiTrend(s,mask),P=pal();
  if(!tr) return htmlPanel(s,title,'Tarih sütunu olmadığı için seyir gösterilemedi.',kpiCard(lbl,fmtCompact(v,y)));
  const last=tr.slice(-24);
  if(mode==='bars') return htmlPanel(s,title,null,el('div',{class:'krow'},kpiCard(lbl,fmtCompact(v,y)),miniBars(last)));
  if(mode==='below') return htmlPanel(s,title,null,kpiCard(lbl,fmtCompact(v,y),null,miniBars(last)));
  const W=200,mx=Math.max(enBuyuk(last.map(x=>x||0)),1),pts=last.map((x,i)=>`${i*W/Math.max(1,last.length-1)} ${40-(x||0)/mx*38}`).join('L'),svg=svgEl('svg',{viewBox:`0 0 ${W} 40`,preserveAspectRatio:'none',class:'kmini','aria-hidden':'true'});
  svg.append(svgEl('path',{d:`M0 40L${pts}L${W} 40Z`,fill:P.cat[0]+'40'}),svgEl('path',{d:`M${pts}`,fill:'none',stroke:P.cat[0],'stroke-width':1.5,'vector-effect':'non-scaling-stroke'}));
  return htmlPanel(s,title,null,kpiCard(lbl,fmtCompact(v,y),null,svg));
}
Object.assign(K2,{
  dot:{label:'Nokta',g:'Sütun ve çubuk',need:'x',build:(s,m,i)=>k2Dot(s,m,i)},
  butterfly:{label:'Çift yönlü çubuk',g:'Sütun ve çubuk',need:'xnum2',title:s=>`Çift yönlü: ${s.y} ve ${s.y2}, ${s.x}`,build:(s,m,i)=>k2Butterfly(s,m,i)},
  varwidth:{label:'Değişken genişlikli sütun',g:'Sütun ve çubuk',need:'xnum2',wide:1,title:s=>`Değişken genişlik: ${s.y} ve ${s.y2}, ${s.x}`,build:(s,m)=>k2VarWidth(s,m)},
  marimekko:{label:'Marimekko',g:'Pay ve parça',need:'xx2',sumOnly:1,wide:1,build:(s,m)=>k2Marimekko(s,m)},
  spectrum:{label:'Durum spektrumu',g:'Pay ve parça',need:'x',sumOnly:1,wide:1,build:(s,m)=>k2Spectrum(s,m)},
  density:{label:'Yoğunluk eğrisi',g:'İlişki',need:'yraw',title:s=>`Yoğunluk eğrisi: ${s.y}`,wide:1,build:(s,m,i)=>k2Density(s,m,i)},
  ecdf:{label:'Kümülatif dağılım',g:'İlişki',need:'yraw',title:s=>`Kümülatif dağılım: ${s.y}`,build:(s,m,i)=>k2Ecdf(s,m,i)},
  regScatter:{label:'Eğilim çizgili dağılım',g:'İlişki',need:'num2',title:s=>`${s.x} ve ${s.y}, eğilim çizgili`,build:(s,m,i)=>k2RegScatter(s,m,i)},
  corr:{label:'Korelasyon matrisi',g:'İlişki',need:'nums',wide:1,once:1,title:()=>'Korelasyon matrisi: sayı sütunları',build:(s,m)=>k2Corr(s,m)},
  gantt:{label:'Gantt',g:'Proje ve süreç',need:'xdd',wide:1,title:s=>`Gantt: ${s.x}, ${s.x2} ile ${s.x3}`,build:(s,m,i)=>k2Gantt(s,m,i)},
  milestone:{label:'Kilometre taşı yol haritası',g:'Proje ve süreç',need:'xd',wide:1,title:s=>`Kilometre taşları: ${s.x}, ${s.x2}`,build:(s,m)=>k2Milestone(s,m)},
  bottleneck:{label:'Süreç ve darboğaz',g:'Proje ve süreç',need:'xnum',title:s=>`Darboğaz: ${s.y}, ${s.x}`,build:(s,m,i)=>k2Bottleneck(s,m,i)},
  ring:{label:'İlerleme halkası',g:'Hedef ve kıyas',need:'num2g',title:s=>`İlerleme halkası: ${s.y} / ${s.y2}`,build:(s,m)=>k2Ring(s,m)},
  thermo:{label:'Termometre',g:'Hedef ve kıyas',need:'num2g',title:s=>`Termometre: ${s.y} / ${s.y2}`,build:(s,m)=>k2Thermo(s,m)},
  targetActual:{label:'Hedef ve gerçekleşen',g:'Hedef ve kıyas',need:'xnum2',title:s=>`Hedef ve gerçekleşen: ${s.y}, ${s.y2}, ${s.x}`,build:(s,m,i)=>k2TargetActual(s,m,i)},
  deltaWf:{label:'Fark şelalesi',g:'Hedef ve kıyas',need:'xnum2',wide:1,title:s=>`Fark şelalesi: ${s.y2} → ${s.y}, ${s.x}`,build:(s,m,i)=>k2DeltaWf(s,m,i)},
  arrow:{label:'Önce ve sonra oku',g:'Hedef ve kıyas',need:'xnum2',wide:1,title:s=>`Önce ve sonra: ${s.y2} → ${s.y}, ${s.x}`,build:(s,m)=>k2Arrow(s,m)},
  stepDelta:{label:'Kademeli fark',g:'Çizgi ve alan',need:'d',wide:1,title:(s,mn)=>`Kademeli fark: ${mn}`,build:(s,m,i)=>k2StepDelta(s,m,i)},
  forecast:{label:'Tahmin konisi',g:'Çizgi ve alan',need:'d',wide:1,title:(s,mn)=>`Tahmin konisi: ${mn}`,build:(s,m,i)=>k2Forecast(s,m,i)},
  control:{label:'Kontrol grafiği',g:'Çizgi ve alan',need:'d',wide:1,title:(s,mn)=>`Kontrol grafiği: ${mn}`,build:(s,m,i)=>k2Control(s,m,i)},
  roll12:{label:'12 dönem kayan toplam',g:'Çizgi ve alan',need:'d',wide:1,title:(s,mn)=>`12 dönem kayan toplam: ${mn}`,build:(s,m,i)=>k2Roll12(s,m,i)},
  bump:{label:'Sıralama değişimi',g:'Çizgi ve alan',need:'dx2',wide:1,title:(s,mn)=>`Sıralama değişimi: ${mn}, ${s.x2}`,build:(s,m,i)=>k2Bump(s,m,i)},
  smallMult:{label:'Küçük çoklu grafikler',g:'Çizgi ve alan',need:'dx2',wide:1,title:(s,mn)=>`Küçük çoklu: ${mn}, ${s.x2}`,build:(s,m)=>k2SmallMult(s,m)},
  season:{label:'Mevsimsellik tablosu',g:'Tablo',need:'d',wide:1,title:(s,mn)=>`Mevsimsellik: ${mn}`,build:(s,m)=>k2Season(s,m)},
  genCard:{label:'Cinsiyet oran kartı',g:'İnsan kaynakları',need:'gen',title:()=>'Cinsiyet oranı',build:(s,m)=>k2GenCard(s,m)},
  genPicto:{label:'Piktogram cinsiyet',g:'İnsan kaynakları',need:'gen',title:()=>'Cinsiyet piktogramı',build:(s,m)=>k2GenPicto(s,m)},
  genAge:{label:'Cinsiyet ve yaş',g:'İnsan kaynakları',need:'gennum',title:s=>`Cinsiyet ve yaş: ${s.y}`,build:(s,m,i)=>k2GenAge(s,m,i)},
  kpiRing:{label:'Halka ilerleme kartı',g:'KPI',need:'num2g',title:s=>`Halka ilerleme: ${s.y} / ${s.y2}`,build:(s,m)=>k2KpiMore(s,m,'ring')},
  kpiSeg:{label:'Bölümlü hedef',g:'KPI',need:'num2g',title:s=>`Bölümlü hedef: ${s.y} / ${s.y2}`,build:(s,m)=>k2KpiMore(s,m,'seg')},
  kpiDuo:{label:'İkili karşılaştırma',g:'KPI',need:'num2g',wide:1,title:s=>`İkili karşılaştırma: ${s.y} ve ${s.y2}`,build:(s,m)=>k2KpiMore(s,m,'duo')},
  kpiBars:{label:'KPI ve mini sütunlar',g:'KPI',need:'y',title:(s,mn)=>`Mini sütunlar: ${mn}`,build:(s,m)=>k2KpiMore(s,m,'bars')},
  kpiBelow:{label:'Değer altı mini sütunlar',g:'KPI',need:'y',title:(s,mn)=>`Değer altı sütunlar: ${mn}`,build:(s,m)=>k2KpiMore(s,m,'below')},
  kpiArea:{label:'Alan trendi kartı',g:'KPI',need:'y',title:(s,mn)=>`Alan trendi: ${mn}`,build:(s,m)=>k2KpiMore(s,m,'area')},
  kpiGauge:{label:'Gauge hedefi kartı',g:'KPI',need:'num2g',title:s=>`Gauge hedefi: ${s.y} / ${s.y2}`,build:(s,m)=>k2Gauge(s,m)}
});
const GEO_K2=[['mapEU','eu'],['mapUS','us'],['mapDE','de'],['mapFR','fr'],['mapGB','gb'],['mapCA','ca'],['mapAU','au'],['mapBR','br'],['mapIN','in'],['mapMX','mx'],['mapES','es'],['mapIT','it'],['mapJP','jp']];
GEO_K2.forEach(([k,id])=>{
  const label=MAPDATA.find(x=>x.id===id).label;
  K2[k]={label:`${label} haritası`,g:'Harita',need:'gmap',map:id,wide:1,title:(s,mn)=>`${label} haritası: ${mn}, ${s.x}`,build:(s,m)=>k2GeoMap(s,m)};
});
/* Gereksinim kuralları */
const K2V={
  yraw:s=>{const c=k2col(s.y);return !!c&&c.type==='number'},
  nums:()=>STATE.columns.filter(c=>c.type==='number'&&c.uniq>1).length>=2,
  xdd:s=>{const a=k2col(s.x2),b=k2col(s.x3);return isDim(k2col(s.x))&&a&&b&&a.type==='date'&&b.type==='date'&&s.x2!==s.x3},
  gen:s=>isGender(k2col(s.x)),
  gennum:s=>{const c=k2col(s.y);return isGender(k2col(s.x))&&!!c&&c.type==='number'},
  gmap:s=>{const yc=k2col(s.y);return (!s.y||(yc&&yc.type==='number'))&&geoFit(k2col(s.x),K2[s.k].map)}
};
function k2DefaultMore(k,o,R){
  const n=K2[k].need,M=R.measures,D=R.dims,Ts=STATE.columns.filter(c=>c.type==='date'&&c.uniq>1);
  if(n==='yraw'){o.y=M[0]&&M[0].name;o.agg=null}
  else if(n==='nums'){o.y=null;o.agg=null}
  else if(n==='xdd'){o.x=D[0]&&D[0].name;o.x2=Ts[0]&&Ts[0].name;o.x3=Ts[1]&&Ts[1].name;o.y=null;o.agg=null}
  else if(n==='gen'){const g=STATE.columns.find(isGender);o.x=g&&g.name;o.y=null;o.agg='count'}
  else if(n==='gennum'){const g=STATE.columns.find(isGender);o.x=g&&g.name;const a=rpAge()||M[0];o.y=a&&a.name;o.agg=null}
  else if(n==='gmap'){const g=STATE.columns.find(c=>geoFit(c,K2[k].map));o.x=g&&g.name}
  return o;
}
function k2CandidatesMore(push){
  const R=rankColumns(),Ms=R.measures,Ds=[...R.dims,...STATE.columns.filter(c=>isDim(c)&&c.uniq>=2&&!R.dims.includes(c))],Ts=STATE.columns.filter(c=>c.type==='date'&&c.uniq>1),vs=[...Ms.map(m=>({y:m.name,agg:m.agg})),{y:null,agg:'count'}],Gs=STATE.columns.filter(isGender);
  Object.entries(K2).forEach(([k,d])=>{
    const add=o=>{const sp={type:'k2',k,wide:!!d.wide,...o};if(k2Valid(sp))push(sp)};
    if(d.need==='yraw') Ms.forEach(m=>add({y:m.name}));
    else if(d.need==='nums') add({});
    else if(d.need==='xdd') Ds.forEach(c=>Ts.forEach(a=>Ts.forEach(b=>{if(a!==b)add({x:c.name,x2:a.name,x3:b.name})})));
    else if(d.need==='gen') Gs.forEach(g=>add({x:g.name,agg:'count'}));
    else if(d.need==='gennum') Gs.forEach(g=>Ms.forEach(m=>add({x:g.name,y:m.name})));
    else if(d.need==='gmap') vs.forEach(v=>STATE.columns.filter(c=>geoFit(c,d.map)).forEach(c=>add({x:c.name,...v})));
  });
}
/* Şablon ve raporlar */
DASHBOARDS.push(
  {id:'pazarlama',label:'Pazarlama panosu',m:'money',dr:'group',words:['gelir','donusum','tiklama','harcama','butce'],dims:['kanal','kampanya','kaynak'],kinds:['kpiStrip','trend','bar','pareto','regScatter']},
  {id:'musteri',label:'Müşteri panosu',m:'money',dr:'entity',words:['ciro','tutar','siparis','puan'],dims:['musteri','segment','sehir'],kinds:['kpiStrip','pareto','treemap','bar','trend']},
  {id:'uretim',label:'Üretim panosu',m:'qty',dr:'group',words:['adet','miktar','fire','sure'],dims:['hat','makine','vardiya','urun'],kinds:['kpiStrip','control','bar','box','bottleneck']},
  {id:'proje',label:'Proje panosu',m:'money',dr:'entity',words:['butce','maliyet','sure','ilerleme'],dims:['proje','gorev','durum','sorumlu'],kinds:['kpiStrip','gantt','spectrum','bar','trend']},
  {id:'satinalma',label:'Satın alma panosu',m:'money',dr:'entity',words:['tutar','maliyet','fiyat','adet'],dims:['tedarikci','kategori','urun'],kinds:['kpiStrip','pareto','trend','bar','variance']}
);
REPORTS.push({id:'satis',label:'Satış raporu'},{id:'finans',label:'Finans raporu'},{id:'ik',label:'İnsan kaynakları raporu'},{id:'stok',label:'Stok raporu'},{id:'projerap',label:'Proje raporu'},{id:'genelrap',label:'Genel rapor'});
function repTopic(id){
  const R=rankColumns(),P=(w,r)=>pickM(w,r),Q=(w,r)=>pickD(w,r),sec=[],t=R.date&&R.date.uniq>1?R.date:null,Ts=STATE.columns.filter(c=>c.type==='date'&&c.uniq>1),chart=(h,sp)=>sec.push({h,sp}),text=(h,txt,table)=>sec.push({h,txt,table});
  const summary=m=>{const mask=computeMask(null);text('Özet',`${fmtInt(mask.reduce((a,b)=>a+b,0))} ${tt('kayıt','records')}.${m?` ${trS(AGG_LABEL[m.agg])} ${m.name}: ${fmtVal(overall(mask,m,m.agg),m)}.`:''}`)};
  const m=id==='satis'?P(['ciro','satis','gelir','tutar']):id==='finans'?P(['gider','maliyet','opex','kar','tutar']):id==='ik'?P(['maas','ucret','kidem','yas'],'level'):id==='stok'?P(['stok','adet','miktar','deger'],'value'):id==='projerap'?P(['butce','maliyet','sure','ilerleme']):R.measures[0];
  const d=id==='satis'?Q(['urun','kategori','musteri','bolge','sehir'],'entity'):id==='finans'?Q(['kalem','hesap','departman','birim']):id==='ik'?Q(['departman','birim','unvan']):id==='stok'?Q(['urun','kategori','depo'],'entity'):id==='projerap'?Q(['proje','gorev','durum','sorumlu']):R.dims[0];
  const v=m?{y:m.name,agg:m.agg}:{y:null,agg:'count'},goal=rpGoal(m);
  summary(m);
  if(id==='satis'){
    if(t) chart('Satış seyri',{type:'line',x:t.name,...v,grain:'auto',wide:true});
    if(t) chart('Yıllara göre',{type:'k2',k:'yoy',x:t.name,...v,wide:true});
    if(d) chart(`${d.name} sıralaması`,{type:'k2',k:'rank',x:d.name,...v});
    if(d&&m) chart('Yoğunlaşma',{type:'k2',k:'pareto',x:d.name,y:m.name,agg:'sum',wide:true});
  }else if(id==='finans'){
    if(t) chart('Dönem seyri',{type:'line',x:t.name,...v,grain:'auto',wide:true});
    if(d&&m) chart('Kalem etkisi',{type:'k2',k:'waterfall',x:d.name,y:m.name,agg:'sum',wide:true});
    if(d&&m&&goal) chart('Hedef ve gerçekleşen',{type:'k2',k:'targetActual',x:d.name,y:m.name,y2:goal.name,agg:m.agg});
    if(t) chart('Kümülatif',{type:'k2',k:'cumul',x:t.name,...v,wide:true});
  }else if(id==='ik'){
    const g=STATE.columns.find(isGender);
    if(g) chart('Cinsiyet dağılımı',{type:'k2',k:'genCard',x:g.name,agg:'count'});
    const age=rpAge();
    if(g&&age) chart('Cinsiyet ve yaş',{type:'k2',k:'genAge',x:g.name,y:age.name});
    if(d) chart(`${d.name} kırılımı`,{type:'bar',x:d.name,y:null,agg:'count'});
    if(d&&m) chart(`${m.name} dağılımı`,{type:'k2',k:'box',x:d.name,y:m.name,agg:m.agg,wide:true});
  }else if(id==='stok'){
    if(d&&m) chart('Stok dağılımı',{type:'k2',k:'treemap',x:d.name,y:m.name,agg:'sum',wide:true});
    if(d&&m) chart('ABC analizi',{type:'k2',k:'pareto',x:d.name,y:m.name,agg:'sum',wide:true});
    if(t) chart('Stok seyri',{type:'line',x:t.name,...v,grain:'auto',wide:true});
  }else if(id==='projerap'){
    if(d&&Ts.length>=2) chart('Takvim',{type:'k2',k:'gantt',x:d.name,x2:Ts[0].name,x3:Ts[1].name,wide:true});
    const st=rpStatus(d);
    if(st) chart('Durum',{type:'k2',k:'spectrum',x:st.name,y:null,agg:'count',wide:true});
    if(d&&m) chart(`${m.name} dağılımı`,{type:'k2',k:'rank',x:d.name,...v});
  }else{
    if(t) chart('Gelişim',{type:'line',x:t.name,...v,grain:'auto',wide:true});
    R.dims.slice(0,2).forEach(c=>chart(`${c.name} kırılımı`,{type:'bar',x:c.name,...v}));
    if(R.measures.length>=2) chart('Sayı sütunları arasındaki ilişki',{type:'k2',k:'corr',wide:true});
  }
  return sec;
}
