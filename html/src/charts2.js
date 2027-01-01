'use strict';
/* Ek grafik, KPI ve harita türleri. Her tür aynı {title,finding,node,table,xl,...} biçimini döndürür. */
const k2col=n=>n?STATE.byName.get(n):null;
const k2Title=s=>{
  const d=K2[s.k];
  const mn=s.y&&s.agg&&s.agg!=='count'?measureName(s):(s.y?s.y:'kayıt sayısı');
  return cap(d.title?d.title(s,mn):`${d.label}: ${mn}, ${s.x}`);
};
function catRows(s,mask,limit){
  const col=k2col(s.x),m=measureOf(s),agg=m?s.agg:'count';
  const ents=[...groupBy(mask,col.values,m,agg).entries()];
  const {head,rest,all}=foldTop(ents,limit||12,m,agg,col);
  const rows=head.map(h=>({k:h.k,v:h.v}));
  if(rest) rows.push({k:'Diğer',v:rest.v,other:true});
  return {col,m,agg,rows,all,rest};
}
function crossData(s,mask,n1,n2){
  const a=k2col(s.x),b=k2col(s.x2),m=measureOf(s),agg=m?s.agg:'count';
  const topA=foldTop([...groupBy(mask,a.values,m,agg).entries()],n1||10,m,agg,a);
  const topB=foldTop([...groupBy(mask,b.values,m,agg).entries()],n2||6,m,agg,b);
  const ka=topA.head.map(h=>h.k),kb=topB.head.map(h=>h.k);
  const seta=new Set(ka),setb=new Set(kb),grid=new Map();
  const av=a.values,bv=b.values,mv=m?m.values:null;
  for(let i=0;i<STATE.N;i++){
    if(!mask[i]||av[i]===null||bv[i]===null) continue;
    const x=seta.has(av[i])?av[i]:'Diğer',y=setb.has(bv[i])?bv[i]:'Diğer',key=x+'\u0000'+y;
    let e=grid.get(key);if(!e){e=newAcc();grid.set(key,e)}
    addAcc(e,mv?mv[i]:null,agg);
  }
  if(topA.rest) ka.push('Diğer');
  if(topB.rest) kb.push('Diğer');
  const P=pal();
  const series=kb.map((k,i)=>({k,color:k==='Diğer'?P.gray:P.cat[i%P.cat.length],data:ka.map(x=>{const e=grid.get(x+'\u0000'+k);return e?finish(e,agg):0})}));
  return {labels:ka,series,m,agg,a,b};
}
function timeRows(s,mask){
  const dc=k2col(s.x),m=measureOf(s),agg=m?s.agg:'count';
  const ts=timeSeries(mask,dc,m,agg,s.grain||'auto');
  if(!ts) return null;
  return {dc,m,agg,ts,labels:ts.periods.map(p=>periodLabel(p,ts.grain)),vals:seriesValues(ts,ts.groups,agg)};
}
const tblOf=(head,rows,num)=>({head,rows,num:num||head.map((_,i)=>i).slice(1)});
/* Kanvas grafikleri için ortak paket */
function k2Canvas(s,id,title,finding,type,labels,datasets,o){
  o=o||{};
  const P=pal(),box=plotBox(id,o.h||(s.wide?280:250)),opt=baseOptions(),fm=o.fmt||(v=>fmtCompact(v,o.m));
  if(o.scales!==false){
    opt.scales=o.scales||{x:noGrid(axis({stacked:!!o.stacked,ticks:{color:P.muted,font:{size:12},maxRotation:0,autoSkip:true,autoSkipPadding:12}})),y:axis({stacked:!!o.stacked,beginAtZero:o.zero!==false,ticks:{color:P.muted,font:{size:12},maxTicksLimit:6,callback:fm}})};
    if(o.horizontal){opt.indexAxis='y';opt.scales={x:axis({stacked:!!o.stacked,beginAtZero:true,ticks:{color:P.muted,font:{size:12},maxTicksLimit:5,callback:fm}}),y:noGrid(axis({stacked:!!o.stacked,ticks:{color:P.ink2,font:{size:12.5},autoSkip:false}}))}}
  }
  opt.interaction=o.interaction||{mode:'index',intersect:false};
  if(o.tip) opt.plugins.tooltip=chartTip(s,o.tip);
  else opt.plugins.tooltip=chartTip(s,ctx=>{
    const i=ctx.dataPoints[0].dataIndex;
    return {title:String(labels?labels[i]:ctx.dataPoints[0].label),rows:ctx.dataPoints.map(d=>[d.dataset.label||title,fm(d.parsed.y!==undefined&&!o.horizontal?d.parsed.y:d.parsed.x??d.parsed),d.dataset.borderColor||d.dataset.backgroundColor])};
  });
  if(o.onClick){opt.onClick=o.onClick;opt.onHover=(e,els)=>{e.native.target.style.cursor=els.length?'pointer':'default'}}
  if(o.opt) o.opt(opt);
  const legend=o.legend?legendRow(datasets.map(d=>[d.label,d.borderColor||d.backgroundColor])):null;
  return {title,finding,legend,caption:o.caption||null,table:o.table||null,xl:o.xl||null,node:box.node,canvas:box.canvas,alt:`${title}. ${finding||''}`,
    draw:()=>new Chart(box.canvas,{type,data:{labels,datasets},options:opt})};
}
const catClick=(s,labels,col,mask)=>(e,els)=>{
  if(!els.length) return;
  const k=labels[els[0].index];
  if(k==='Diğer') return;
  const cv=col.values;
  onPick(s,clickXY(e),k,()=>toggleFilter(s.x,k),()=>drillRows(s,`${s.x} = ${k}`,i=>cv[i]===k,mask));
};
function k2Stack(s,mask,id,pct,horizontal,noStack){
  const d=crossData(s,mask,horizontal?10:12,6),title=k2Title(s);
  if(!d.labels.length) return {title,empty:true};
  const tot=d.labels.map((_,i)=>d.series.reduce((a,x)=>a+(x.data[i]||0),0));
  const ds=d.series.map(x=>({label:x.k,backgroundColor:x.color,hoverBackgroundColor:x.color,borderColor:x.color,maxBarThickness:40,data:pct?x.data.map((v,i)=>tot[i]?(v||0)/tot[i]*100:0):x.data}));
  const fmt=pct?(v=>`${pctS(nf2.format(v))}`):(v=>fmtCompact(v,d.m));
  const best=tot.map((v,i)=>[v,i]).sort((a,b)=>b[0]-a[0])[0];
  const xl={kind:horizontal?'bar':'column',labels:d.labels,catName:s.x,fmt:pct?'0.0':excelFmtFor(d.m),series:ds.map(x=>({name:x.label,values:x.data}))};
  const table=tblOf([s.x,...d.series.map(x=>x.k)],d.labels.map((l,i)=>[l,...ds.map(x=>pct?`${pctS(nf2.format(x.data[i]))}`:fmtVal(x.data[i],d.m))]));
  return k2Canvas(s,id,title,pct?`Her ${s.x} kendi içinde %100.`:`En yüksek toplam: ${d.labels[best[1]]} (${fmtVal(best[0],d.m)}).`,'bar',d.labels,ds,{m:d.m,fmt,stacked:!noStack,horizontal,legend:true,table,xl,h:horizontal?Math.max(220,d.labels.length*30+60):280,onClick:catClick(s,d.labels,d.a,mask)});
}
function k2CatChart(s,mask,id,type,o){
  const c=catRows(s,mask,o&&o.limit),title=k2Title(s);
  if(!c.rows.length) return {title,empty:true};
  if(type==='pie'&&c.rows.some(r=>r.v<0)) return {title,finding:'Negatif değer olduğu için bu grafik gösterilemez. Çubuk kullan.',empty:true};
  const P=pal(),labels=c.rows.map(r=>r.k),data=c.rows.map(r=>r.v),total=data.reduce((a,b)=>a+(b||0),0);
  const top=c.rows[0],fin=`En yüksek: ${top.k} (${fmtVal(top.v,c.m)}${total>0&&(c.agg==='sum'||c.agg==='count')?`, ${pctS(nf2.format(top.v/total*100))}`:''}).`;
  const table=tblOf([s.x,cap(measureName(s))],c.rows.map(r=>[r.k,fmtVal(r.v,c.m)]));
  const xl={kind:'column',labels,catName:s.x,fmt:excelFmtFor(c.m),series:[{name:cap(measureName(s)),values:data}]};
  return {c,P,labels,data,total,title,fin,table,xl};
}
function k2Pie(s,mask,id,hole){
  const r=k2CatChart(s,mask,id,'pie',{limit:7});
  if(r.empty) return r;
  const P=r.P,colors=r.labels.map((k,i)=>k==='Diğer'?P.gray:P.cat[i%P.cat.length]);
  const ds=[{label:r.title,data:r.data,backgroundColor:colors,borderColor:P.surface,borderWidth:2}];
  const out=k2Canvas(s,id,r.title,r.fin,hole?'doughnut':'pie',r.labels,ds,{scales:false,m:r.c.m,interaction:{mode:'nearest',intersect:true},table:r.table,xl:r.xl,h:260,
    tip:ctx=>{const p=ctx.dataPoints[0];return {title:p.label,main:fmtVal(p.parsed,r.c.m),rows:[['Pay',`${pctS(nf2.format(p.parsed/r.total*100))}`]],hint:ixOf(s).drill?'Tıkla: filtrele veya detaya git':null}},
    onClick:catClick(s,r.labels,r.c.col,mask),opt:o=>{if(hole)o.cutout='58%';o.maintainAspectRatio=false}});
  out.legend=legendRow(r.labels.map((l,i)=>[l,colors[i]]),true);
  return out;
}
function k2Time(s,mask,id,fn){
  const t=timeRows(s,mask),title=k2Title(s);
  if(!t) return {title,empty:true};
  return fn(t,title);
}
function htmlPanel(s,title,finding,node,o){
  o=o||{};
  return {title,finding,node,table:o.table||null,xl:o.xl||null,legend:o.legend||null,caption:o.caption||null};
}
/* Ağaç haritası: en iyi oranlı yerleşim */
function squarify(items,x,y,w,h){
  const out=[],total=items.reduce((a,b)=>a+b.v,0);
  if(!total||!items.length) return out;
  const scale=w*h/total;
  let rest=items.map(i=>({...i,a:i.v*scale}));
  while(rest.length){
    const horizontal=w>=h,side=horizontal?h:w;
    let row=[],sum=0,best=Infinity;
    for(const it of rest){
      const s2=sum+it.a,mx=Math.max(it.a,enBuyuk(row.map(r=>r.a))),mn=Math.min(it.a,enKucuk(row.map(r=>r.a)));
      const worst=Math.max(side*side*mx/(s2*s2),s2*s2/(side*side*mn));
      if(row.length&&worst>best) break;
      row.push(it);sum=s2;best=worst;
    }
    const thick=sum/side;let pos=0;
    row.forEach(it=>{
      const len=it.a/thick;
      out.push({...it,x:horizontal?x:x+pos,y:horizontal?y+pos:y,w:horizontal?thick:len,h:horizontal?len:thick});
      pos+=len;
    });
    if(horizontal){x+=thick;w-=thick}else{y+=thick;h-=thick}
    rest=rest.slice(row.length);
  }
  return out;
}
const svgEl=(t,a)=>{const e=document.createElementNS('http://www.w3.org/2000/svg',t);Object.entries(a||{}).forEach(([k,v])=>e.setAttribute(k,v));return e};
function k2Click(s,node,label,col,val,mask){
  if(s.id===undefined) return node;
  node.style.cursor='pointer';
  node.addEventListener('click',e=>{const cv=col.values;onPick(s,clickXY(e),label,()=>toggleFilter(col.name,val),()=>drillRows(s,`${col.name} = ${val}`,i=>cv[i]===val,mask))});
  return node;
}
function k2Treemap(s,mask){
  const c=catRows(s,mask,14),title=k2Title(s);
  if(!c.rows.length) return {title,empty:true};
  const pos=c.rows.filter(r=>r.v>0);
  if(!pos.length) return {title,finding:'Pozitif değer yok.',empty:true};
  const W=900,H=340,P=pal(),total=pos.reduce((a,b)=>a+b.v,0),svg=svgEl('svg',{viewBox:`0 0 ${W} ${H}`,class:'k2svg',role:'img','aria-label':title});
  squarify(pos,0,0,W,H).forEach((r,i)=>{
    const color=r.k==='Diğer'?P.gray:P.cat[i%P.cat.length],g=svgEl('g');
    g.append(svgEl('rect',{x:r.x+1,y:r.y+1,width:Math.max(0,r.w-2),height:Math.max(0,r.h-2),fill:color}));
    if(r.w>70&&r.h>34){
      const t=svgEl('text',{x:r.x+8,y:r.y+20,fill:'#fff','font-size':14,'font-weight':600});t.textContent=r.k.length>Math.floor(r.w/8)?r.k.slice(0,Math.floor(r.w/8)-1)+'…':r.k;g.append(t);
      const t2=svgEl('text',{x:r.x+8,y:r.y+38,fill:'#fff','font-size':13});t2.textContent=`${pctS(nf2.format(r.v/total*100))}`;g.append(t2);
    }
    if(s.id!==undefined){
      htmlTip(s,g,()=>({title:r.k,main:fmtVal(r.v,c.m),rows:[['Pay',`${pctS(nf2.format(r.v/total*100))}`]]}));
      if(r.k!=='Diğer') k2Click(s,g,r.k,c.col,r.k,mask);
    }
    svg.append(g);
  });
  return htmlPanel(s,title,`En büyük: ${pos[0].k} (${pctS(nf2.format(pos[0].v/total*100))}).`,svg,{table:tblOf([s.x,cap(measureName(s))],c.rows.map(r=>[r.k,fmtVal(r.v,c.m)])),xl:{kind:'bar',labels:c.rows.map(r=>r.k),catName:s.x,fmt:excelFmtFor(c.m),series:[{name:cap(measureName(s)),values:c.rows.map(r=>r.v)}]}});
}
function k2Sunburst(s,mask){
  const d=crossData(s,mask,8,5),title=k2Title(s);
  if(!d.labels.length) return {title,empty:true};
  const P=pal(),R=170,cx=180,cy=180,svg=svgEl('svg',{viewBox:'0 0 360 360',class:'k2svg k2sq',role:'img','aria-label':title});
  const tot=d.labels.map((_,i)=>d.series.reduce((a,x)=>a+Math.max(0,x.data[i]||0),0)),total=tot.reduce((a,b)=>a+b,0);
  if(!total) return {title,empty:true};
  const arc=(a0,a1,r0,r1)=>{const p=(r,a)=>[cx+r*Math.sin(a),cy-r*Math.cos(a)],[x0,y0]=p(r1,a0),[x1,y1]=p(r1,a1),[x2,y2]=p(r0,a1),[x3,y3]=p(r0,a0),lg=a1-a0>Math.PI?1:0;return `M${x0} ${y0}A${r1} ${r1} 0 ${lg} 1 ${x1} ${y1}L${x2} ${y2}A${r0} ${r0} 0 ${lg} 0 ${x3} ${y3}Z`};
  let a=0;
  d.labels.forEach((l,i)=>{
    const a1=a+tot[i]/total*Math.PI*2*.9999,color=l==='Diğer'?P.gray:P.cat[i%P.cat.length];
    const p=svgEl('path',{d:arc(a,a1,50,110),fill:color,stroke:P.surface});
    if(s.id!==undefined) htmlTip(s,p,()=>({title:l,main:fmtVal(tot[i],d.m),rows:[['Pay',`${pctS(nf2.format(tot[i]/total*100))}`]]}));
    svg.append(p);
    let b=a;
    d.series.forEach(x=>{
      const v=Math.max(0,x.data[i]||0);if(!v)return;
      const b1=b+v/total*Math.PI*2*.9999;
      const q=svgEl('path',{d:arc(b,b1,112,R),fill:color,opacity:.62,stroke:P.surface});
      if(s.id!==undefined) htmlTip(s,q,()=>({title:`${l}, ${x.k}`,main:fmtVal(v,d.m),rows:[[`${l} içinde`,`${pctS(nf2.format(v/tot[i]*100))}`]]}));
      svg.append(q);b=b1;
    });
    a=a1;
  });
  return htmlPanel(s,title,`İç halka ${s.x}, dış halka ${s.x2}.`,svg,{legend:legendRow(d.labels.map((l,i)=>[l,l==='Diğer'?P.gray:P.cat[i%P.cat.length]]),true),table:tblOf([s.x,...d.series.map(x=>x.k)],d.labels.map((l,i)=>[l,...d.series.map(x=>fmtVal(x.data[i],d.m))])),xl:{kind:'bar',labels:d.labels,catName:s.x,fmt:excelFmtFor(d.m),series:d.series.map(x=>({name:x.k,values:x.data}))}});
}
function k2Funnel(s,mask){
  const c=catRows(s,mask,8),title=k2Title(s);
  if(!c.rows.length) return {title,empty:true};
  const mx=Math.max(enBuyuk(c.rows.map(r=>Math.abs(r.v||0))),1),P=pal();
  const node=el('div',{class:'funnel'},c.rows.map((r,i)=>{
    const prev=i?c.rows[i-1].v:null;
    const row=el('div',{class:'fr'},el('span',{class:'fl',text:r.k}),el('div',{class:'ft'},el('i',{style:`width:${Math.max(2,Math.abs(r.v||0)/mx*100)}%;background:${P.cat[0]}`})),el('b',{text:fmtVal(r.v,c.m)}),el('span',{class:'finding fp',text:prev?`${pctS(nf2.format(r.v/prev*100))}`:''}));
    if(s.id!==undefined&&!r.other) k2Click(s,row,r.k,c.col,r.k,mask);
    return row;
  }));
  return htmlPanel(s,title,`Sağdaki yüzde bir önceki adıma oranıdır. Sıralama değere göredir.`,node,{table:tblOf([s.x,cap(measureName(s))],c.rows.map(r=>[r.k,fmtVal(r.v,c.m)])),xl:{kind:'bar',labels:c.rows.map(r=>r.k),catName:s.x,fmt:excelFmtFor(c.m),series:[{name:cap(measureName(s)),values:c.rows.map(r=>r.v)}]}});
}
function k2Gauge(s,mask){
  const y=k2col(s.y),t=k2col(s.y2),title=k2Title(s),v=overall(mask,y,s.agg),goal=t?overall(mask,t,t.agg):null;
  if(v===null||!goal) return {title,finding:'Hedef sütunu değer içermiyor.',empty:true};
  const r=v/goal,cl=Math.max(0,Math.min(1.5,r))/1.5,P=pal(),arc=f=>{const a=Math.PI*(1-f);return [150+110*Math.cos(a),150-110*Math.sin(a)]},[ex,ey]=arc(cl),[gx,gy]=arc(1/1.5);
  const svg=svgEl('svg',{viewBox:'0 0 300 180',class:'k2svg k2g',role:'img','aria-label':`${title}: ${pctS(nf2.format(r*100))}`});
  svg.append(svgEl('path',{d:'M40 150A110 110 0 0 1 260 150',fill:'none',stroke:P.grid,'stroke-width':24}));
  svg.append(svgEl('path',{d:`M40 150A110 110 0 0 1 ${ex} ${ey}`,fill:'none',stroke:P.cat[0],'stroke-width':24}));
  svg.append(svgEl('line',{x1:gx,y1:gy-16,x2:gx,y2:gy+16,stroke:P.ink||'#0b0b0b','stroke-width':3}));
  const t1=svgEl('text',{x:150,y:138,'text-anchor':'middle','font-size':34,'font-weight':700,fill:'currentColor'});t1.textContent=`${pctS(nf2.format(r*100))}`;svg.append(t1);
  return htmlPanel(s,title,`${fmtVal(v,y)} / hedef ${fmtVal(goal,t)}. Çizgi %100 hedefidir.`,svg,{table:tblOf(['Ölçü','Değer'],[[s.y,fmtVal(v,y)],[s.y2,fmtVal(goal,t)],['Oran',`${pctS(nf2.format(r*100))}`]]),xl:{kind:'column',labels:[s.y,s.y2],catName:'Ölçü',fmt:excelFmtFor(y),series:[{name:'Değer',values:[v,goal]}]}});
}
function k2Bullet(s,mask){
  const a=k2col(s.x),y=k2col(s.y),t=k2col(s.y2),title=k2Title(s);
  const ga=groupBy(mask,a.values,y,s.agg),gt=groupBy(mask,a.values,t,t.agg);
  const rows=[...ga.entries()].map(([k,e])=>({k,v:finish(e,s.agg),g:gt.get(k)?finish(gt.get(k),t.agg):null})).sort((p,q)=>(q.v||0)-(p.v||0)).slice(0,12);
  if(!rows.length) return {title,empty:true};
  const mx=Math.max(enBuyuk(rows.flatMap(r=>[Math.abs(r.v||0),Math.abs(r.g||0)])),1),P=pal();
  const node=el('div',{class:'bullet'},rows.map(r=>{
    const pct=r.g?r.v/r.g:null,row=el('div',{class:'fr'},el('span',{class:'fl',text:r.k}),el('div',{class:'ft'},el('i',{style:`width:${Math.max(1,Math.abs(r.v||0)/mx*100)}%;background:${P.cat[0]}`}),r.g!==null?el('u',{style:`left:${Math.abs(r.g)/mx*100}%`}):null),el('b',{text:fmtVal(r.v,y)}),el('span',{class:'finding fp',text:pct===null?'':`${pctS(nf2.format(pct*100))}`}));
    if(s.id!==undefined){htmlTip(s,row,()=>({title:r.k,main:fmtVal(r.v,y),rows:[['Hedef',fmtVal(r.g,t)],['Gerçekleşme',pct===null?'—':`${pctS(nf2.format(pct*100))}`]]}));k2Click(s,row,r.k,a,r.k,mask)}
    return row;
  }));
  return htmlPanel(s,title,`Çizgi hedefi gösterir (${s.y2}).`,node,{table:tblOf([s.x,s.y,s.y2,'Gerçekleşme'],rows.map(r=>[r.k,fmtVal(r.v,y),fmtVal(r.g,t),r.g?`${pctS(nf2.format(r.v/r.g*100))}`:''])),xl:{kind:'bar',labels:rows.map(r=>r.k),catName:s.x,fmt:excelFmtFor(y),series:[{name:s.y,values:rows.map(r=>r.v)},{name:s.y2,values:rows.map(r=>r.g)}]}});
}
function k2Box(s,mask,id){
  const a=k2col(s.x),y=k2col(s.y),title=k2Title(s),map=new Map();
  for(let i=0;i<STATE.N;i++){if(!mask[i]||a.values[i]===null||y.values[i]===null)continue;const k=a.values[i];if(!map.has(k))map.set(k,[]);map.get(k).push(y.values[i])}
  const q=(v,p)=>{const f=(v.length-1)*p,l=Math.floor(f),h=Math.ceil(f);return v[l]+(v[h]-v[l])*(f-l)};
  const rows=[...map.entries()].map(([k,v])=>{v.sort((x,z)=>x-z);return {k,n:v.length,min:v[0],q1:q(v,.25),med:q(v,.5),q3:q(v,.75),max:v[v.length-1]}}).sort((p,z)=>z.med-p.med).slice(0,12);
  if(!rows.length) return {title,empty:true};
  const P=pal(),labels=rows.map(r=>r.k);
  const ds=[{label:'1. ile 3. çeyrek arası',data:rows.map(r=>[r.q1,r.q3]),backgroundColor:P.cat[0]+'66',borderColor:P.cat[0],borderWidth:1,maxBarThickness:40,grouped:false},
    {type:'line',label:'Medyan',data:rows.map(r=>r.med),showLine:false,pointStyle:'line',pointRadius:14,pointBorderWidth:3,borderColor:P.ink||'#111',backgroundColor:P.ink||'#111'},
    {type:'line',label:'En düşük',data:rows.map(r=>r.min),showLine:false,pointStyle:'crossRot',pointRadius:4,borderColor:P.muted,backgroundColor:P.muted},
    {type:'line',label:'En yüksek',data:rows.map(r=>r.max),showLine:false,pointStyle:'crossRot',pointRadius:4,borderColor:P.muted,backgroundColor:P.muted}];
  return k2Canvas(s,id,title,`En yüksek medyan: ${rows[0].k} (${fmtVal(rows[0].med,y)}).`,'bar',labels,ds,{m:y,zero:false,legend:true,h:280,
    tip:ctx=>{const r=rows[ctx.dataPoints[0].dataIndex];return {title:r.k,rows:[['Kayıt',fmtInt(r.n)],['En yüksek',fmtVal(r.max,y)],['3. çeyrek',fmtVal(r.q3,y)],['Medyan',fmtVal(r.med,y)],['1. çeyrek',fmtVal(r.q1,y)],['En düşük',fmtVal(r.min,y)]]}},
    table:tblOf([s.x,'En düşük','1. çeyrek','Medyan','3. çeyrek','En yüksek'],rows.map(r=>[r.k,fmtVal(r.min,y),fmtVal(r.q1,y),fmtVal(r.med,y),fmtVal(r.q3,y),fmtVal(r.max,y)])),
    xl:{kind:'column',labels,catName:s.x,fmt:excelFmtFor(y),series:[{name:'Medyan',values:rows.map(r=>r.med)}]}});
}
function k2Calendar(s,mask){
  const dc=k2col(s.x),m=measureOf(s),agg=m?s.agg:'count',title=k2Title(s);
  const g=groupBy(mask,dc.values,m,agg);
  if(!g.size) return {title,empty:true};
  const keys=[...g.keys()].sort((a,b)=>a-b),last=keys[keys.length-1],first=Math.max(keys[0],last-370*DAY);
  const vals=[...g.entries()].filter(([k])=>k>=first).map(([,a])=>finish(a,agg)).filter(v=>v!==null);
  const mn=enKucuk(vals),mx=enBuyuk(vals),P=pal(),ramp=P.ramp,cell=13,start=first-((new Date(first).getUTCDay()+6)%7)*DAY;
  const weeks=Math.ceil((last-start)/DAY/7)+1,svg=svgEl('svg',{viewBox:`0 0 ${weeks*cell+34} ${7*cell+22}`,class:'k2svg',role:'img','aria-label':title});
  ['Pzt','Çar','Cum'].forEach((d,i)=>{const t=svgEl('text',{x:0,y:20+i*2*cell+9,'font-size':9,fill:P.muted});t.textContent=d;svg.append(t)});
  let lastM=-1;
  for(let t=start;t<=last;t+=DAY){
    const w=Math.floor((t-start)/DAY/7),dw=(new Date(t).getUTCDay()+6)%7,a=g.get(t),mth=new Date(t).getUTCMonth();
    if(dw===0&&mth!==lastM){const l=svgEl('text',{x:30+w*cell,y:10,'font-size':9,fill:P.muted});l.textContent=TR_MONTH_NAMES[mth].slice(0,3);svg.append(l);lastM=mth}
    if(t<first) continue;
    const v=a?finish(a,agg):null;
    const r=svgEl('rect',{x:30+w*cell,y:16+dw*cell,width:cell-2,height:cell-2,rx:2,fill:v===null?P.grid:ramp[Math.min(ramp.length-1,Math.floor((mx>mn?(v-mn)/(mx-mn):.5)*ramp.length))]});
    if(s.id!==undefined&&v!==null){htmlTip(s,r,()=>({title:fmtDate(t),main:fmtVal(v,m)}));if(ixOf(s).drill){r.style.cursor='pointer';r.addEventListener('click',()=>{const cv=dc.values;drillRows(s,fmtDate(t),i=>cv[i]===t,mask)})}}
    svg.append(r);
  }
  const dayRows=keys.filter(k=>k>=first);
  return htmlPanel(s,title,`En yüksek gün değeri ${fmtVal(mx,m)}. Son 12 ay gösterilir.`,svg,{table:tblOf(['Gün',cap(measureName(s))],dayRows.map(k=>[fmtDate(k),fmtVal(finish(g.get(k),agg),m)])),xl:xlOf('line',dayRows.map(fmtDate),'Gün',m,[{name:cap(measureName(s)),values:dayRows.map(k=>finish(g.get(k),agg))}]),legend:el('div',{class:'legend',style:'align-items:center'},el('span',{text:fmtCompact(mn,m)}),el('span',{style:'gap:1px'},ramp.map(h=>el('i',{style:`background:${h};width:18px;height:8px;border-radius:0`}))),el('span',{text:fmtCompact(mx,m)}))});
}
function k2SparkTable(s,mask){
  const a=k2col(s.x),dc=k2col(s.x2),m=measureOf(s),agg=m?s.agg:'count',title=k2Title(s);
  const top=foldTop([...groupBy(mask,a.values,m,agg).entries()],12,m,agg,a).head;
  if(!top.length) return {title,empty:true};
  const tb=el('table',{class:'t'},el('thead',null,el('tr',null,el('th',{text:s.x}),el('th',{class:'n',text:cap(measureName(s))}),el('th',{text:'Seyir'}),el('th',{class:'n',text:'Son dönem'}))),
    el('tbody',null,top.map(r=>{
      const sub=maskFor(mask,a,r.k),ts=timeSeries(sub,dc,m,agg,'auto');
      const v=ts?seriesValues(ts,ts.groups,agg):[];
      return el('tr',null,el('td',{text:r.k}),el('td',{class:'n',text:fmtVal(r.v,m)}),el('td',null,spark(v.slice(-24))),el('td',{class:'n',text:v.length?fmtVal(v[v.length-1],m):''}));
    })));
  return htmlPanel(s,title,null,el('div',{class:'tw'},tb),{xl:{kind:'bar',labels:top.map(r=>r.k),catName:s.x,fmt:excelFmtFor(m),series:[{name:cap(measureName(s)),values:top.map(r=>r.v)}]}});
}
/* KPI kartları */
function kpiCard(label,value,sub,extra){return el('div',{class:'kcard'},el('div',{class:'kl',text:label}),el('div',{class:'kv',text:value}),sub?el('div',{class:'ks',text:sub}):null,extra||null)}
function k2Kpi(s,mask,mode){
  const y=k2col(s.y),agg=y?s.agg:'count',title=k2Title(s),T=dateColumn(),lbl=y&&agg!=='count'?`${AGG_LABEL[agg]} ${y.name}`:'Kayıt sayısı',v=overall(mask,y,agg);
  let node,finding=null,tbl=[[lbl,fmtVal(v,y)]];
  if(mode==='big') node=kpiCard(lbl,fmtCompact(v,y),fmtVal(v,y));
  else if(mode==='delta'||mode==='spark'){
    let d=null,sp=null;
    if(T&&T.uniq>1){const ts=timeSeries(mask,T,y,agg,'auto');if(ts){const vals=seriesValues(ts,ts.groups,agg);sp=spark(vals.slice(-24));const c=lastComparison(ts,vals);if(c&&c.pct!==null)d=`${c.pct>=0?'▲':'▼'} ${pctS(nf2.format(Math.abs(c.pct)))} ${c.label}, ${tt(GRAIN_PREV[c.grain]+' göre','vs the previous '+c.grain)}`}}
    node=kpiCard(lbl,fmtCompact(v,y),d,mode==='spark'?sp:null);
    if(!T) finding='Tarih sütunu olmadığı için kıyas yapılamadı.';
  }else if(mode==='target'||mode==='progress'){
    const t=k2col(s.y2),g=overall(mask,t,t.agg),p=g?v/g:null;
    const bar=mode==='progress'?el('div',{class:'kbar'},el('i',{style:`width:${Math.min(100,Math.max(0,(p||0)*100))}%`})):null;
    node=kpiCard(lbl,fmtCompact(v,y),tt(`Hedef ${fmtCompact(g,t)}, gerçekleşme ${p===null?'—':'%'+nf2.format(p*100)}`,`Target ${fmtCompact(g,t)}, achieved ${p===null?'—':nf2.format(p*100)+'%'}`),bar);
    tbl.push([s.y2,fmtVal(g,t)]);
  }else if(mode==='top'||mode==='bottom'){
    const c=k2col(s.x),e=[...groupBy(mask,c.values,y,agg).entries()].map(([k,a])=>({k,v:finish(a,agg)})).filter(x=>x.v!==null).sort((p,q)=>q.v-p.v);
    if(!e.length) return {title,empty:true};
    const r=mode==='top'?e[0]:e[e.length-1];
    node=kpiCard(tt(`${mode==='top'?'En yüksek':'En düşük'} ${c.name}`,`${mode==='top'?'Highest':'Lowest'} ${c.name}`),r.k,fmtVal(r.v,y));
    tbl=[[r.k,fmtVal(r.v,y)]];
  }else if(mode==='strip'){
    const list=rankColumns().measures.slice(0,5);
    node=el('div',{class:'kstrip'},list.map(c=>kpiCard(`${AGG_LABEL[c.agg]} ${c.name}`,fmtCompact(overall(mask,c,c.agg),c))),kpiCard('Kayıt',fmtInt(mask.reduce((a,b)=>a+b,0))));
    tbl=list.map(c=>[c.name,fmtVal(overall(mask,c,c.agg),c)]);
  }else{ /* count */
    const c=k2col(s.x);node=kpiCard(`Farklı ${c.name}`,fmtInt(groupBy(mask,c.values,null,'count').size));
    tbl=[[c.name,String(groupBy(mask,c.values,null,'count').size)]];
  }
  return htmlPanel(s,title,finding,node,{table:tblOf(['Ölçü','Değer'],tbl),xl:null});
}
/* Haritalar */
function k2MapBubble(s,mask){
  const col=k2col(s.x),m=measureOf(s),agg=m?s.agg:'count',title=k2Title(s);
  const ents=[...groupBy(mask,col.values,m,agg).entries()].map(([k,a])=>({k,v:finish(a,agg),p:GEO.il.get(geoFold(k))})).filter(e=>e.p&&e.v>0);
  if(!ents.length) return {title,empty:true};
  const P=pal(),svg=svgEl('svg',{viewBox:TR_VIEWBOX,class:'trmap',role:'img','aria-label':title});
  TR_MAP.forEach(p=>svg.append(svgEl('path',{d:p.path,fill:P.grid,stroke:P.surface,'stroke-width':.7})));
  const mx=enBuyuk(ents.map(e=>e.v));
  ents.sort((a,b)=>b.v-a.v).forEach(e=>{
    const c=svgEl('circle',{r:Math.max(3,Math.sqrt(e.v/mx)*34),fill:P.cat[0],'fill-opacity':.62,stroke:P.cat[0],'data-il':e.p.name});
    if(s.id!==undefined){htmlTip(s,c,()=>({title:e.k,main:fmtVal(e.v,m)}));k2Click(s,c,e.k,col,e.k,mask)}
    svg.append(c);
  });
  /* Konum için çizim sonrası ölçü gerekir */
  const place=()=>{svg.querySelectorAll('circle').forEach(c=>{const p=TR_MAP.findIndex(x=>x.name===c.getAttribute('data-il'));const b=svg.children[p].getBBox();c.setAttribute('cx',b.x+b.width/2);c.setAttribute('cy',b.y+b.height/2)})};
  return {...htmlPanel(s,title,`En yüksek: ${ents[0].k} (${fmtVal(ents[0].v,m)}). Kabarcık alanı değerle orantılıdır.`,svg,{table:tblOf([s.x,cap(measureName(s))],ents.map(e=>[e.k,fmtVal(e.v,m)])),xl:{kind:'bar',labels:ents.slice(0,40).map(e=>e.k),catName:s.x,fmt:excelFmtFor(m),series:[{name:cap(measureName(s)),values:ents.slice(0,40).map(e=>e.v)}]}}),draw:()=>{place();return {destroy(){},resize(){}}}};
}
const WORLD=(()=>{
  let cache=null;
  return ()=>{
    if(cache) return cache;
    const names=new Map();
    Object.entries(COUNTRY_TR).forEach(([id,n])=>{(Array.isArray(n)?n:[n]).forEach(x=>names.set(geoFold(x),id))});
    Object.entries(COUNTRY_EN).forEach(([id,n])=>{(Array.isArray(n)?n:[n]).forEach(x=>names.set(geoFold(x),id))});
    const fc=topojson.feature(WORLD_TOPO,WORLD_TOPO.objects.countries);
    const proj=([lon,lat])=>[(lon+180)*2.6,(90-Math.max(-60,lat))*2.9];
    const paths=fc.features.map(f=>{
      const polys=f.geometry?(f.geometry.type==='Polygon'?[f.geometry.coordinates]:f.geometry.coordinates):[];
      const unwrap=r=>{let cross=false;for(let i=1;i<r.length;i++)if(Math.abs(r[i][0]-r[i-1][0])>180)cross=true;return cross?r.map(([x,y])=>[Math.min(180,x<0?x+360:x),y]):r};
      return {id:String(f.id),name:f.properties.name,d:polys.map(p=>p.map(r=>'M'+unwrap(r).map(proj).map(q=>q[0].toFixed(1)+' '+q[1].toFixed(1)).join('L')+'Z').join('')).join('')};
    });
    cache={names,paths};
    return cache;
  };
})();
function worldKind(c){
  if(!c||!c.counts||c.type!=='category') return false;
  const W=WORLD();let hit=0,n=0;
  for(const k of c.counts.keys()){n++;if(W.names.has(geoFold(k)))hit++}
  return n>=2&&hit>=2&&hit/n>=.6;
}
function k2World(s,mask){
  const col=k2col(s.x),m=measureOf(s),agg=m?s.agg:'count',title=k2Title(s),W=WORLD();
  const ents=[...groupBy(mask,col.values,m,agg).entries()].map(([k,a])=>({k,v:finish(a,agg),id:W.names.get(geoFold(k))}));
  const by=new Map(ents.filter(e=>e.id).map(e=>[e.id,e])),miss=ents.filter(e=>!e.id).map(e=>e.k);
  if(!by.size) return {title,empty:true};
  const vals=[...by.values()].map(e=>e.v).filter(v=>typeof v==='number'),mn=enKucuk(vals),mx=enBuyuk(vals),P=pal(),ramp=P.ramp;
  const svg=svgEl('svg',{viewBox:'0 0 936 435',class:'k2svg',role:'img','aria-label':title});
  W.paths.forEach(p=>{
    const e=by.get(p.id),pa=svgEl('path',{d:p.d,fill:e&&typeof e.v==='number'?ramp[Math.min(ramp.length-1,Math.floor((mx>mn?(e.v-mn)/(mx-mn):.5)*ramp.length))]:P.grid,stroke:P.surface,'stroke-width':.4});
    if(s.id!==undefined&&e){htmlTip(s,pa,()=>({title:e.k,main:fmtVal(e.v,m)}));k2Click(s,pa,e.k,col,e.k,mask)}
    svg.append(pa);
  });
  const rows=[...by.values()].sort((a,b)=>(b.v||0)-(a.v||0));
  return htmlPanel(s,title,`En yüksek: ${rows[0].k} (${fmtVal(rows[0].v,m)}).`,svg,{caption:miss.length?`Haritada bulunamayan: ${miss.slice(0,5).join(', ')}.`:null,table:tblOf([s.x,cap(measureName(s))],rows.map(e=>[e.k,fmtVal(e.v,m)])),xl:{kind:'bar',labels:rows.slice(0,40).map(e=>e.k),catName:s.x,fmt:excelFmtFor(m),series:[{name:cap(measureName(s)),values:rows.slice(0,40).map(e=>e.v)}]}});
}
const barDs=(label,color,data,extra)=>({label,backgroundColor:color,hoverBackgroundColor:color,borderColor:color,maxBarThickness:36,order:2,data,...(extra||{})});
const lineDs=(label,color,data,extra)=>({type:'line',label,borderColor:color,backgroundColor:color,borderWidth:2,pointRadius:0,pointHoverRadius:4,tension:0,order:1,clip:false,data,...(extra||{})});
const xlOf=(kind,labels,cat,m,series)=>({kind,labels,catName:cat,fmt:excelFmtFor(m),series});
const K2={
  stackC:{label:'Yığılmış sütun',g:'Sütun ve çubuk',need:'xx2',wide:1,build:(s,m,i)=>k2Stack(s,m,i,false,false)},
  stack100C:{label:'%100 yığılmış sütun',g:'Sütun ve çubuk',need:'xx2',wide:1,build:(s,m,i)=>k2Stack(s,m,i,true,false)},
  stackB:{label:'Yığılmış çubuk',g:'Sütun ve çubuk',need:'xx2',build:(s,m,i)=>k2Stack(s,m,i,false,true)},
  stack100B:{label:'%100 yığılmış çubuk',g:'Sütun ve çubuk',need:'xx2',build:(s,m,i)=>k2Stack(s,m,i,true,true)},
  cluster:{label:'Kümelenmiş sütun',g:'Sütun ve çubuk',need:'xx2',wide:1,build:(s,m,i)=>k2Stack(s,m,i,false,false,true)},
  column:{label:'Sütun',g:'Sütun ve çubuk',need:'x',build(s,mask,id){
    const r=k2CatChart(s,mask,id,'bar');if(r.empty||!r.c)return r;
    return k2Canvas(s,id,r.title,r.fin,'bar',r.labels,[barDs(cap(measureName(s)),r.P.cat[0],r.data,{borderRadius:{topLeft:3,topRight:3},borderSkipped:false})],{m:r.c.m,table:r.table,xl:r.xl,onClick:catClick(s,r.labels,r.c.col,mask)});
  }},
  rank:{label:'İlk 10 sıralaması',g:'Sütun ve çubuk',need:'x',title:(s,mn)=>`İlk 10: ${mn}, ${s.x}`,build(s,mask,id){
    const c=k2col(s.x),m=measureOf(s),agg=m?s.agg:'count',title=k2Title(s);
    const rows=[...groupBy(mask,c.values,m,agg).entries()].map(([k,a])=>({k,v:finish(a,agg)})).filter(r=>r.v!==null).sort((a,b)=>b.v-a.v).slice(0,10);
    if(!rows.length)return {title,empty:true};
    const labels=rows.map((r,i)=>r.k);
    return k2Canvas(s,id,title,`1. ${rows[0].k} (${fmtVal(rows[0].v,m)}).`,'bar',labels,[barDs(cap(measureName(s)),pal().cat[0],rows.map(r=>r.v))],{m,horizontal:true,h:Math.max(200,rows.length*30+40),onClick:catClick(s,labels,c,mask),table:tblOf(['Sıra',s.x,cap(measureName(s))],rows.map((r,i)=>[String(i+1),r.k,fmtVal(r.v,m)]),[0,2]),xl:xlOf('bar',labels,s.x,m,[{name:cap(measureName(s)),values:rows.map(r=>r.v)}])});
  }},
  lollipop:{label:'Lolipop',g:'Sütun ve çubuk',need:'x',build(s,mask,id){
    const r=k2CatChart(s,mask,id,'bar');if(r.empty||!r.c)return r;
    const P=r.P;
    return k2Canvas(s,id,r.title,r.fin,'bar',r.labels,[barDs('Değer',P.cat[0],r.data,{maxBarThickness:3}),lineDs(cap(measureName(s)),P.cat[0],r.data,{showLine:false,pointRadius:7,pointHoverRadius:8})],{m:r.c.m,table:r.table,xl:r.xl,onClick:catClick(s,r.labels,r.c.col,mask)});
  }},
  lineMark:{label:'İşaretli çizgi',g:'Çizgi ve alan',need:'d',wide:1,build:(s,mask,id)=>k2Time(s,mask,id,(t,title)=>k2Canvas(s,id,title,null,'line',t.labels,[lineDs(cap(measureName(s)),pal().cat[0],t.vals,{pointRadius:3})],{m:t.m,table:tblOf(['Dönem',cap(measureName(s))],t.labels.map((l,i)=>[l,fmtVal(t.vals[i],t.m)])),xl:xlOf('line',t.labels,'Dönem',t.m,[{name:cap(measureName(s)),values:t.vals}])}))},
  area:{label:'Alan',g:'Çizgi ve alan',need:'d',wide:1,build:(s,mask,id)=>k2Time(s,mask,id,(t,title)=>{const c=pal().cat[0];return k2Canvas(s,id,title,null,'line',t.labels,[lineDs(cap(measureName(s)),c,t.vals,{fill:'origin',backgroundColor:c+'40'})],{m:t.m,table:tblOf(['Dönem',cap(measureName(s))],t.labels.map((l,i)=>[l,fmtVal(t.vals[i],t.m)])),xl:xlOf('line',t.labels,'Dönem',t.m,[{name:cap(measureName(s)),values:t.vals}])})})},
  cumul:{label:'Kümülatif',g:'Çizgi ve alan',need:'d',wide:1,build:(s,mask,id)=>k2Time(s,mask,id,(t,title)=>{let a=0;const c=t.vals.map(v=>{a+=v||0;return a});return k2Canvas(s,id,title,`Dönem sonu: ${fmtVal(a,t.m)}.`,'line',t.labels,[lineDs('Kümülatif',pal().cat[0],c)],{m:t.m,table:tblOf(['Dönem','Dönem','Kümülatif'],t.labels.map((l,i)=>[l,fmtVal(t.vals[i],t.m),fmtVal(c[i],t.m)])),xl:xlOf('line',t.labels,'Dönem',t.m,[{name:'Kümülatif',values:c}])})})},
  moving:{label:'Hareketli ortalama',g:'Çizgi ve alan',need:'d',wide:1,build:(s,mask,id)=>k2Time(s,mask,id,(t,title)=>{
    const n=3,ma=t.vals.map((_,i)=>{if(i<n-1)return null;const w=t.vals.slice(i-n+1,i+1).filter(v=>v!==null);return w.length===n?w.reduce((a,b)=>a+b,0)/n:null});
    return k2Canvas(s,id,title,`Son ${n} dönemin ortalaması.`,'line',t.labels,[lineDs(cap(measureName(s)),pal().gray,t.vals),lineDs(`${n} dönem ortalaması`,pal().cat[0],ma,{borderWidth:2.5})],{m:t.m,legend:true,table:tblOf(['Dönem','Değer','Ortalama'],t.labels.map((l,i)=>[l,fmtVal(t.vals[i],t.m),fmtVal(ma[i],t.m)])),xl:xlOf('line',t.labels,'Dönem',t.m,[{name:'Değer',values:t.vals},{name:'Ortalama',values:ma}])});
  })},
  yoy:{label:'Yıllara göre aylık kıyas',g:'Çizgi ve alan',need:'d',wide:1,title:(s,mn)=>`Yıllara göre aylık kıyas: ${mn}`,build(s,mask,id){
    const dc=k2col(s.x),m=measureOf(s),agg=m?s.agg:'count',title=k2Title(s),by=new Map();
    for(let i=0;i<STATE.N;i++){if(!mask[i]||dc.values[i]===null)continue;const d=new Date(dc.values[i]),y=d.getUTCFullYear(),mo=d.getUTCMonth();if(!by.has(y))by.set(y,Array.from({length:12},()=>newAcc()));addAcc(by.get(y)[mo],m?m.values[i]:null,agg)}
    if(!by.size)return {title,empty:true};
    const P=pal(),years=[...by.keys()].sort().slice(-5),ds=years.map((y,i)=>lineDs(String(y),P.cat[i%P.cat.length],by.get(y).map(a=>a.rows?finish(a,agg):null),{pointRadius:2}));
    return k2Canvas(s,id,title,null,'line',TR_MONTH_NAMES,ds,{m,legend:true,table:tblOf(['Ay',...years.map(String)],TR_MONTH_NAMES.map((l,i)=>[l,...ds.map(d=>fmtVal(d.data[i],m))])),xl:xlOf('line',TR_MONTH_NAMES,'Ay',m,ds.map(d=>({name:d.label,values:d.data})))});
  }},
  lineStack:{label:'Yığılmış alan',g:'Çizgi ve alan',need:'dx2',wide:1,build:(s,mask,id)=>k2AreaSplit(s,mask,id,false)},
  area100:{label:'%100 yığılmış alan',g:'Çizgi ve alan',need:'dx2',wide:1,build:(s,mask,id)=>k2AreaSplit(s,mask,id,true)},
  multiLine:{label:'Çok seri çizgi',g:'Çizgi ve alan',need:'dx2',wide:1,build(s,mask,id){const o=k2Split(s,mask);if(!o)return {title:k2Title(s),empty:true};const title=k2Title(s);return k2Canvas(s,id,title,null,'line',o.labels,o.series.map(x=>lineDs(x.k,x.color,x.data)),{m:o.m,legend:true,table:tblOf(['Dönem',...o.series.map(x=>x.k)],o.labels.map((l,i)=>[l,...o.series.map(x=>fmtVal(x.data[i],o.m))])),xl:xlOf('line',o.labels,'Dönem',o.m,o.series.map(x=>({name:x.k,values:x.data})))})}},
  pie:{label:'Pasta',g:'Pay ve parça',need:'x',sumOnly:1,build:(s,m,i)=>k2Pie(s,m,i,false)},
  donut:{label:'Halka',g:'Pay ve parça',need:'x',sumOnly:1,build:(s,m,i)=>k2Pie(s,m,i,true)},
  treemap:{label:'Ağaç haritası',g:'Pay ve parça',need:'x',sumOnly:1,wide:1,build:(s,m)=>k2Treemap(s,m)},
  sunburst:{label:'Güneş patlaması',g:'Pay ve parça',need:'xx2',sumOnly:1,build:(s,m)=>k2Sunburst(s,m)},
  funnel:{label:'Huni',g:'Pay ve parça',need:'x',build:(s,m)=>k2Funnel(s,m)},
  pareto:{label:'Pareto',g:'Pay ve parça',need:'x',sumOnly:1,wide:1,build(s,mask,id){
    const c=k2col(s.x),m=measureOf(s),agg=m?s.agg:'count',title=k2Title(s);
    const all=[...groupBy(mask,c.values,m,agg).entries()].map(([k,a])=>({k,v:finish(a,agg)})).filter(r=>r.v>0).sort((a,b)=>b.v-a.v);
    if(!all.length)return {title,empty:true};
    const total=all.reduce((a,b)=>a+b.v,0),rows=all.slice(0,20),labels=rows.map(r=>r.k);let run=0;const cum=all.map(r=>{run+=r.v;return run/total*100});
    const n80=cum.findIndex(x=>x>=80)+1,P=pal(),fm=v=>fmtCompact(v,m),more=all.length-rows.length;
    const find=(n80?tt(`İlk ${n80} değer toplamın %80'ini oluşturuyor.`,`The first ${n80} values make up 80% of the total.`):'')+(more?tt(` En büyük 20 değer gösteriliyor; ${fmtInt(more)} değer daha var, toplamın ${pctS(nf2.format(100-cum[19]))} kadarı onlarda.`,` Showing the 20 largest values; ${fmtInt(more)} more hold ${pctS(nf2.format(100-cum[19]))} of the total.`):'');
    return k2Canvas(s,id,title,find.trim()||null,'bar',labels,[barDs(cap(measureName(s)),P.cat[0],rows.map(r=>r.v),{yAxisID:'y'}),lineDs('Kümülatif %',P.cat[1],cum.slice(0,20),{yAxisID:'p',pointRadius:3})],{m,legend:true,
      scales:{x:noGrid(axis({ticks:{color:P.muted,font:{size:12},maxRotation:0,autoSkip:true}})),y:axis({beginAtZero:true,ticks:{color:P.muted,font:{size:12},maxTicksLimit:5,callback:fm}}),p:{position:'right',min:0,max:100,grid:{display:false},ticks:{color:P.muted,font:{size:12},callback:v=>`${pctS(v)}`}}},
      tip:ctx=>{const i=ctx.dataPoints[0].dataIndex;return {title:labels[i],main:fm(rows[i].v),rows:[['Kümülatif',`${pctS(nf2.format(cum[i]))}`]]}},onClick:catClick(s,labels,c,mask),
      table:tblOf([s.x,cap(measureName(s)),'Kümülatif'],rows.map((r,i)=>[r.k,fmtVal(r.v,m),`${pctS(nf2.format(cum[i]))}`])),xl:xlOf('column',labels,s.x,m,[{name:cap(measureName(s)),values:rows.map(r=>r.v)}])});
  }},
  waterfall:{label:'Şelale',g:'Pay ve parça',need:'x',sumOnly:1,wide:1,build(s,mask,id){
    const r=k2CatChart(s,mask,id,'bar',{limit:10});if(r.empty||!r.c)return r;
    const P=r.P;let run=0;const labels=[...r.labels,'Toplam'],bars=r.data.map(v=>{const a=run;run+=v||0;return [a,run]});bars.push([0,run]);
    const colors=[...r.data.map(v=>(v||0)>=0?P.cat[0]:P.cat[1]),P.gray];
    return k2Canvas(s,id,r.title,`Toplam: ${fmtVal(run,r.c.m)}.`,'bar',labels,[{label:cap(measureName(s)),data:bars,backgroundColor:colors,hoverBackgroundColor:colors,maxBarThickness:48}],{m:r.c.m,
      tip:ctx=>{const i=ctx.dataPoints[0].dataIndex;return {title:labels[i],main:fmtVal(i<r.data.length?r.data[i]:run,r.c.m),rows:[['Birikimli',fmtVal(bars[i][1],r.c.m)]]}},table:tblOf([s.x,cap(measureName(s)),'Birikimli'],labels.map((l,i)=>[l,fmtVal(i<r.data.length?r.data[i]:run,r.c.m),fmtVal(bars[i][1],r.c.m)])),xl:xlOf('column',labels,s.x,r.c.m,[{name:cap(measureName(s)),values:[...r.data,run]}])});
  }},
  scatterL:{label:'Çizgili dağılım',g:'İlişki',need:'num2',title:s=>`${s.x} ve ${s.y}, sıralı çizgi`,build(s,mask,id){
    const a=k2col(s.x),b=k2col(s.y),title=k2Title(s),pts=[];
    for(let i=0;i<STATE.N;i++)if(mask[i]&&a.values[i]!==null&&b.values[i]!==null)pts.push({x:a.values[i],y:b.values[i]});
    if(!pts.length)return {title,empty:true};
    pts.sort((p,q)=>p.x-q.x);const sm=pts.length>800?pts.filter((_,i)=>i%Math.ceil(pts.length/800)===0):pts,P=pal();
    return k2Canvas(s,id,title,null,'scatter',null,[{label:s.y,data:sm,showLine:true,borderColor:P.cat[0],backgroundColor:P.cat[0],pointRadius:2,borderWidth:1.5}],{m:b,zero:false,interaction:{mode:'nearest',intersect:false},
      scales:{x:axis({type:'linear',title:{display:true,text:s.x,color:P.ink2},ticks:{color:P.muted,callback:v=>fmtCompact(v,a)}}),y:axis({title:{display:true,text:s.y,color:P.ink2},ticks:{color:P.muted,callback:v=>fmtCompact(v,b)}})},
      tip:ctx=>{const p=ctx.dataPoints[0];return {title,rows:[[s.x,fmtVal(p.parsed.x,a)],[s.y,fmtVal(p.parsed.y,b)]]}},xl:{kind:'scatter',series:[{name:s.y,points:sm}],xName:s.x,yName:s.y,xFmt:excelFmtFor(a),yFmt:excelFmtFor(b)}});
  }},
  bubble:{label:'Kabarcık',g:'İlişki',need:'xnum3',title:(s)=>`Kabarcık: ${s.y} ve ${s.y2}, ${s.x} bazında`,build(s,mask,id){
    const c=k2col(s.x),a=k2col(s.y),b=k2col(s.y2),title=k2Title(s);
    const ga=groupBy(mask,c.values,a,a.agg),gb=groupBy(mask,c.values,b,b.agg),gn=groupBy(mask,c.values,null,'count');
    const keys=[...gn.entries()].sort((p,q)=>q[1].rows-p[1].rows).slice(0,25).map(e=>e[0]);
    const rows=keys.map(k=>({k,x:finish(ga.get(k),a.agg),y:finish(gb.get(k),b.agg),n:gn.get(k).rows})).filter(r=>r.x!==null&&r.y!==null);
    if(!rows.length)return {title,empty:true};
    const mx=enBuyuk(rows.map(r=>r.n)),P=pal();
    return k2Canvas(s,id,title,'Kabarcık büyüklüğü kayıt sayısıdır.','bubble',null,[{label:s.x,data:rows.map(r=>({x:r.x,y:r.y,r:4+Math.sqrt(r.n/mx)*20})),backgroundColor:P.cat[0]+'80',borderColor:P.cat[0]}],{interaction:{mode:'nearest',intersect:true},
      scales:{x:axis({title:{display:true,text:s.y,color:P.ink2},ticks:{color:P.muted,callback:v=>fmtCompact(v,a)}}),y:axis({title:{display:true,text:s.y2,color:P.ink2},ticks:{color:P.muted,callback:v=>fmtCompact(v,b)}})},
      tip:ctx=>{const r=rows[ctx.dataPoints[0].dataIndex];return {title:r.k,rows:[[s.y,fmtVal(r.x,a)],[s.y2,fmtVal(r.y,b)],['Kayıt',fmtInt(r.n)]]}},table:tblOf([s.x,s.y,s.y2,'Kayıt'],rows.map(r=>[r.k,fmtVal(r.x,a),fmtVal(r.y,b),fmtInt(r.n)])),xl:{kind:'scatter',series:[{name:s.x,points:rows.map(r=>({x:r.x,y:r.y}))}],xName:s.y,yName:s.y2,xFmt:excelFmtFor(a),yFmt:excelFmtFor(b)}});
  }},
  radar:{label:'Radar',g:'İlişki',need:'x',build:(s,mask,id)=>k2RadarOne(s,mask,id,false)},
  radarFill:{label:'Dolgulu radar',g:'İlişki',need:'x',build:(s,mask,id)=>k2RadarOne(s,mask,id,true)},
  box:{label:'Kutu',g:'İlişki',need:'xnum',wide:1,title:(s)=>`Kutu grafiği: ${s.y}, ${s.x} bazında`,build:(s,m,i)=>k2Box(s,m,i)},
  combo:{label:'Birleşik sütun ve çizgi',g:'Hedef ve kıyas',need:'dnum2',wide:1,title:s=>`${s.y} ve ${s.y2}, zamana göre`,build(s,mask,id){
    const dc=k2col(s.x),a=k2col(s.y),b=k2col(s.y2),title=k2Title(s),ts=timeSeries(mask,dc,a,a.agg,'auto');
    if(!ts)return {title,empty:true};
    const labels=ts.periods.map(p=>periodLabel(p,ts.grain)),v1=seriesValues(ts,ts.groups,a.agg),v2=seriesValues(ts,groupBy(mask,ts.keys,b,b.agg),b.agg),P=pal();
    return k2Canvas(s,id,title,'İki seri aynı eksende çizilir, karşılaştırma için aynı birimde olmalıdır.','bar',labels,[barDs(s.y,P.cat[0],v1),lineDs(s.y2,P.cat[1],v2,{pointRadius:2})],{m:a,legend:true,table:tblOf(['Dönem',s.y,s.y2],labels.map((l,i)=>[l,fmtVal(v1[i],a),fmtVal(v2[i],b)])),xl:xlOf('column',labels,'Dönem',a,[{name:s.y,values:v1},{name:s.y2,values:v2}])});
  }},
  bullet:{label:'Hedef çizgili çubuk',g:'Hedef ve kıyas',need:'xnum2',title:s=>`${s.y}, hedef ${s.y2}, ${s.x} bazında`,build:(s,m)=>k2Bullet(s,m)},
  gauge:{label:'Gösterge',g:'Hedef ve kıyas',need:'num2g',title:s=>`Gösterge: ${s.y} / ${s.y2}`,build:(s,m)=>k2Gauge(s,m)},
  dumbbell:{label:'Halter (iki ölçü farkı)',g:'Hedef ve kıyas',need:'xnum2',title:s=>`${s.y} ve ${s.y2} farkı, ${s.x} bazında`,build(s,mask,id){
    const c=k2col(s.x),a=k2col(s.y),b=k2col(s.y2),title=k2Title(s),ga=groupBy(mask,c.values,a,a.agg),gb=groupBy(mask,c.values,b,b.agg);
    const rows=[...ga.entries()].map(([k,e])=>({k,a:finish(e,a.agg),b:gb.get(k)?finish(gb.get(k),b.agg):null})).filter(r=>r.a!==null&&r.b!==null).sort((p,q)=>q.a-p.a).slice(0,12);
    if(!rows.length)return {title,empty:true};
    const P=pal(),labels=rows.map(r=>r.k);
    return k2Canvas(s,id,title,null,'bar',labels,[{label:'Fark',data:rows.map(r=>[r.a,r.b]),backgroundColor:P.grid,hoverBackgroundColor:P.grid,maxBarThickness:4,grouped:false},lineDs(s.y,P.cat[0],rows.map(r=>r.a),{showLine:false,pointRadius:6}),lineDs(s.y2,P.cat[1],rows.map(r=>r.b),{showLine:false,pointRadius:6})],{m:a,zero:false,table:tblOf([s.x,s.y,s.y2,'Fark'],rows.map(r=>[r.k,fmtVal(r.a,a),fmtVal(r.b,b),fmtVal(r.a-r.b,a)])),xl:xlOf('column',labels,s.x,a,[{name:s.y,values:rows.map(r=>r.a)},{name:s.y2,values:rows.map(r=>r.b)}]),opt:o=>{}, legend:false});
  }},
  variance:{label:'Fark sütunu',g:'Hedef ve kıyas',need:'xnum2',wide:1,title:s=>`Fark: ${s.y} − ${s.y2}, ${s.x} bazında`,build(s,mask,id){
    const c=k2col(s.x),a=k2col(s.y),b=k2col(s.y2),title=k2Title(s),ga=groupBy(mask,c.values,a,a.agg),gb=groupBy(mask,c.values,b,b.agg);
    const rows=[...ga.entries()].map(([k,e])=>{const x=finish(e,a.agg),y=gb.get(k)?finish(gb.get(k),b.agg):null;return {k,d:x!==null&&y!==null?x-y:null,x,y}}).filter(r=>r.d!==null).sort((p,q)=>q.d-p.d).slice(0,15);
    if(!rows.length)return {title,empty:true};
    const P=pal(),labels=rows.map(r=>r.k),colors=rows.map(r=>r.d>=0?P.cat[0]:P.cat[1]);
    return k2Canvas(s,id,title,null,'bar',labels,[{label:'Fark',data:rows.map(r=>r.d),backgroundColor:colors,hoverBackgroundColor:colors,maxBarThickness:36}],{m:a,table:tblOf([s.x,s.y,s.y2,'Fark'],rows.map(r=>[r.k,fmtVal(r.x,a),fmtVal(r.y,b),fmtVal(r.d,a)])),xl:xlOf('column',labels,s.x,a,[{name:'Fark',values:rows.map(r=>r.d)}]),onClick:catClick(s,labels,c,mask)});
  }},
  slope:{label:'Eğim (ilk ve son dönem)',g:'Hedef ve kıyas',need:'xd',title:(s,mn)=>`Eğim: ${mn}, ${s.x}, ilk ve son yıl`,build(s,mask,id){
    const c=k2col(s.x),dc=k2col(s.x2),m=measureOf(s),agg=m?s.agg:'count',title=k2Title(s),by=new Map();
    for(let i=0;i<STATE.N;i++){if(!mask[i]||c.values[i]===null||dc.values[i]===null)continue;const y=new Date(dc.values[i]).getUTCFullYear(),k=c.values[i];if(!by.has(y))by.set(y,new Map());const mp=by.get(y);if(!mp.has(k))mp.set(k,newAcc());addAcc(mp.get(k),m?m.values[i]:null,agg)}
    const years=[...by.keys()].sort();
    if(years.length<2)return {title,finding:'Bu grafik için en az iki yıl gerekir.',empty:true};
    const y0=years[0],y1=years[years.length-1],keys=foldTop([...groupBy(mask,c.values,m,agg).entries()],8,m,agg,c).head.map(h=>h.k),P=pal();
    const ds=keys.map((k,i)=>lineDs(k,P.cat[i%P.cat.length],[by.get(y0).get(k)?finish(by.get(y0).get(k),agg):null,by.get(y1).get(k)?finish(by.get(y1).get(k),agg):null],{pointRadius:4}));
    return k2Canvas(s,id,title,null,'line',[String(y0),String(y1)],ds,{m,legend:true,table:tblOf([s.x,String(y0),String(y1)],keys.map((k,i)=>[k,fmtVal(ds[i].data[0],m),fmtVal(ds[i].data[1],m)])),xl:xlOf('line',[String(y0),String(y1)],'Yıl',m,ds.map(d=>({name:d.label,values:d.data})))});
  }},
  calendar:{label:'Takvim ısı haritası',g:'Tablo',need:'d',wide:1,title:(s,mn)=>`Takvim: ${mn}, günlük`,build:(s,m)=>k2Calendar(s,m)},
  sparkT:{label:'Küçük çizgili tablo',g:'Tablo',need:'xd',wide:1,title:(s,mn)=>`Seyir tablosu: ${mn}, ${s.x}`,build:(s,m)=>k2SparkTable(s,m)},
  kpiBig:{label:'KPI kartı',g:'KPI',need:'y',title:(s,mn)=>`KPI: ${mn}`,build:(s,m)=>k2Kpi(s,m,'big')},
  kpiDelta:{label:'KPI ve değişim',g:'KPI',need:'y',title:(s,mn)=>`KPI ve değişim: ${mn}`,build:(s,m)=>k2Kpi(s,m,'delta')},
  kpiSpark:{label:'KPI ve küçük çizgi',g:'KPI',need:'y',title:(s,mn)=>`KPI ve seyir: ${mn}`,build:(s,m)=>k2Kpi(s,m,'spark')},
  kpiTarget:{label:'KPI ve hedef',g:'KPI',need:'num2g',title:s=>`KPI ve hedef: ${s.y} / ${s.y2}`,build:(s,m)=>k2Kpi(s,m,'target')},
  kpiProg:{label:'İlerleme çubuğu',g:'KPI',need:'num2g',title:s=>`İlerleme: ${s.y} / ${s.y2}`,build:(s,m)=>k2Kpi(s,m,'progress')},
  kpiTop:{label:'En yüksek kartı',g:'KPI',need:'x',title:(s,mn)=>`En yüksek ${s.x}: ${mn}`,build:(s,m)=>k2Kpi(s,m,'top')},
  kpiLow:{label:'En düşük kartı',g:'KPI',need:'x',title:(s,mn)=>`En düşük ${s.x}: ${mn}`,build:(s,m)=>k2Kpi(s,m,'bottom')},
  kpiStrip:{label:'KPI şeridi',g:'KPI',need:'y',wide:1,once:1,title:()=>'KPI şeridi',build:(s,m)=>k2Kpi(s,m,'strip')},
  mapBub:{label:'İl kabarcık haritası',g:'Harita',need:'il',wide:1,title:(s,mn)=>`Kabarcık haritası: ${mn}, ${s.x}`,build:(s,m)=>k2MapBubble(s,m)},
  world:{label:'Dünya haritası',g:'Harita',need:'world',wide:1,title:(s,mn)=>`Dünya haritası: ${mn}, ${s.x}`,build:(s,m)=>k2World(s,m)}
};
function k2Split(s,mask){
  const dc=k2col(s.x),sc=k2col(s.x2),m=measureOf(s),agg=m?s.agg:'count',ts=timeSeries(mask,dc,m,agg,'auto');
  if(!ts) return null;
  const {head,rest}=foldTop([...groupBy(mask,sc.values,m,agg).entries()],6,m,agg,null),keep=new Set(head.map(h=>h.k)),by=new Map(head.map(h=>[h.k,new Map()]));
  if(rest) by.set('Diğer',new Map());
  for(let i=0;i<STATE.N;i++){
    if(!mask[i]||ts.keys[i]===null||sc.values[i]===null) continue;
    const mp=by.get(keep.has(sc.values[i])?sc.values[i]:'Diğer');
    let a=mp.get(ts.keys[i]);if(!a){a=newAcc();mp.set(ts.keys[i],a)}
    addAcc(a,m?m.values[i]:null,agg);
  }
  const P=pal();
  return {m,labels:ts.periods.map(p=>periodLabel(p,ts.grain)),series:[...by.entries()].map(([k,mp],i)=>({k,color:k==='Diğer'?P.gray:P.cat[i%P.cat.length],data:seriesValues(ts,mp,agg)}))};
}
function k2AreaSplit(s,mask,id,pct){
  const o=k2Split(s,mask),title=k2Title(s);
  if(!o) return {title,empty:true};
  const tot=o.labels.map((_,i)=>o.series.reduce((a,x)=>a+(x.data[i]||0),0));
  const ds=o.series.map(x=>lineDs(x.k,x.color,pct?x.data.map((v,i)=>tot[i]?(v||0)/tot[i]*100:0):x.data,{fill:true,backgroundColor:x.color+'b0',borderWidth:1}));
  return k2Canvas(s,id,title,null,'line',o.labels,ds,{m:o.m,fmt:pct?(v=>`${pctS(nf2.format(v))}`):undefined,stacked:true,legend:true,table:tblOf(['Dönem',...ds.map(d=>d.label)],o.labels.map((l,i)=>[l,...ds.map(d=>pct?`${pctS(nf2.format(d.data[i]))}`:fmtVal(d.data[i],o.m))])),xl:xlOf('line',o.labels,'Dönem',o.m,ds.map(d=>({name:d.label,values:d.data})))});
}
function k2RadarOne(s,mask,id,fill){
  const r=k2CatChart(s,mask,id,'radar',{limit:10});
  if(r.empty||!r.c) return r;
  const c=r.P.cat[0];
  return k2Canvas(s,id,r.title,r.fin,'radar',r.labels,[{label:cap(measureName(s)),data:r.data,borderColor:c,backgroundColor:fill?c+'55':'transparent',fill:!!fill,pointRadius:3,borderWidth:2}],{m:r.c.m,scales:false,table:r.table,xl:r.xl,h:300,interaction:{mode:'nearest',intersect:false},opt:o=>{o.scales={r:{beginAtZero:true,grid:{color:r.P.grid},angleLines:{color:r.P.grid},pointLabels:{color:r.P.ink2,font:{size:12}},ticks:{color:r.P.muted,backdropColor:'transparent',callback:v=>fmtCompact(v,r.c.m)}}}}});
}
const k2Needs=k=>K2[k].need;
function k2Valid(s){
  const d=K2[s.k];if(!d) return false;
  const c=k2col,n=d.need,isN=x=>x&&x.type==='number',isD=x=>x&&x.type==='date';
  const yOk=!s.y||isN(c(s.y));
  switch(n){
    case 'x': return isDim(c(s.x))&&yOk;
    case 'xx2': return isDim(c(s.x))&&isDim(c(s.x2))&&s.x!==s.x2&&yOk;
    case 'd': return isD(c(s.x))&&yOk;
    case 'dx2': return isD(c(s.x))&&isDim(c(s.x2))&&yOk;
    case 'xd': return isDim(c(s.x))&&isD(c(s.x2))&&yOk;
    case 'y': return !!c(s.y)&&isN(c(s.y));
    case 'num2': return isN(c(s.x))&&isN(c(s.y));
    case 'num2g': return isN(c(s.y))&&isN(c(s.y2));
    case 'xnum': return isDim(c(s.x))&&isN(c(s.y));
    case 'xnum2': case 'xnum3': return isDim(c(s.x))&&isN(c(s.y))&&isN(c(s.y2));
    case 'dnum2': return isD(c(s.x))&&isN(c(s.y))&&isN(c(s.y2));
    case 'il': return !!c(s.x)&&geoKind(c(s.x))==='il'&&yOk;
    case 'world': return !!c(s.x)&&worldKind(c(s.x))&&yOk;
  }
  return K2V[n]?!!K2V[n](s):false;
}
function k2Default(k,cur){
  const {measures:M,dims:D,date:T}=rankColumns(),d=K2[k],n=d.need;
  const first=M[0]||null,goal=rpGoal(first),sec=goal||M.find(c=>c!==first);
  const y=first?first.name:null,y2=sec?sec.name:null,ag=M[0]?M[0].agg:'count',x=D[0]?D[0].name:null,x2=D[1]?D[1].name:null,t=T&&T.uniq>1?T.name:null;
  const o={type:'k2',k,y,agg:d.sumOnly&&first?'sum':(first?first.agg:ag),wide:!!d.wide};
  if(n==='x'||n==='xnum') {o.x=x}
  else if(n==='xx2'){o.x=x;o.x2=x2}
  else if(n==='d'){o.x=t}
  else if(n==='dx2'){o.x=t;o.x2=x}
  else if(n==='xd'){o.x=x;o.x2=t}
  else if(n==='num2'){o.x=M[0]&&M[0].name;o.y=y2;o.agg=null}
  else if(n==='num2g'){o.y2=y2}
  else if(n==='xnum2'||n==='xnum3'){o.x=x;o.y2=y2}
  else if(n==='dnum2'){o.x=t;o.y2=y2}
  else if(n==='il'){const g=STATE.columns.find(c=>geoKind(c)==='il');o.x=g&&g.name}
  else if(n==='world'){const g=STATE.columns.find(c=>worldKind(c));o.x=g&&g.name}
  else k2DefaultMore(k,o,{measures:M,dims:D,date:T});
  return k2Valid(o)?o:null;
}
function buildK2(s,mask,id){return K2[s.k].build(s,mask,id)}
/* Listeye eklenecek bütün birleşimler */
function k2Candidates(push){
  const R=rankColumns(),Ms=[...R.measures],Ds=[...R.dims,...STATE.columns.filter(c=>isDim(c)&&c.uniq>=2&&!R.dims.includes(c))],Ts=STATE.columns.filter(c=>c.type==='date'&&c.uniq>1);
  const vs=[...Ms.map(m=>({y:m.name,agg:m.agg})),{y:null,agg:'count'}];
  Object.entries(K2).forEach(([k,d])=>{
    const vv=d.sumOnly?vs.filter(v=>v.agg==='sum'||v.agg==='count'):vs,w=!!d.wide;
    const add=o=>{const sp={type:'k2',k,wide:w,...o};if(k2Valid(sp))push(sp)};
    switch(d.need){
      case 'x':vv.forEach(v=>Ds.forEach(c=>add({x:c.name,...v})));break;
      case 'xx2':vv.forEach(v=>{for(let i=0;i<Ds.length;i++)for(let j=0;j<Ds.length;j++)if(i!==j&&Ds[j].uniq<=40)add({x:Ds[i].name,x2:Ds[j].name,...v})});break;
      case 'd':Ts.forEach(t=>vv.forEach(v=>add({x:t.name,...v})));break;
      case 'dx2':Ts.forEach(t=>vv.forEach(v=>Ds.filter(c=>c.uniq<=30).forEach(c=>add({x:t.name,x2:c.name,...v}))));break;
      case 'xd':Ts.forEach(t=>vv.forEach(v=>Ds.forEach(c=>add({x:c.name,x2:t.name,...v}))));break;
      case 'y':if(d.once)add({y:Ms[0]&&Ms[0].name,agg:Ms[0]&&Ms[0].agg});else Ms.forEach(m=>add({y:m.name,agg:m.agg}));break;
      case 'num2':for(let i=0;i<Ms.length;i++)for(let j=i+1;j<Ms.length;j++)add({x:Ms[i].name,y:Ms[j].name});break;
      case 'num2g':Ms.forEach(a=>Ms.forEach(b=>{if(a!==b)add({y:a.name,y2:b.name,agg:a.agg})}));break;
      case 'xnum':Ms.forEach(m=>Ds.forEach(c=>add({x:c.name,y:m.name,agg:m.agg})));break;
      case 'xnum2':case 'xnum3':Ds.forEach(c=>Ms.forEach(a=>Ms.forEach(b=>{if(a!==b)add({x:c.name,y:a.name,y2:b.name,agg:a.agg})})));break;
      case 'dnum2':Ts.forEach(t=>Ms.forEach(a=>Ms.forEach(b=>{if(a!==b)add({x:t.name,y:a.name,y2:b.name,agg:a.agg})})));break;
      case 'il':vs.forEach(v=>STATE.columns.filter(c=>geoKind(c)==='il').forEach(c=>add({x:c.name,...v})));break;
      case 'world':vs.forEach(v=>STATE.columns.filter(c=>worldKind(c)).forEach(c=>add({x:c.name,...v})));break;
    }
  });
  k2CandidatesMore(push);
}
/* ---------- Dashboard şablonları ve raporlar ---------- */
/* pickM / pickD / rpGoal: rolepick.js (önce değer, sonra başlık) */
function recipeSpecs(words,dimWords,kinds,mRole,dRole){
  const {measures:M,dims:D,date:T}=rankColumns(),m=pickM(words,mRole),d=pickD(dimWords,dRole),d2=D.find(x=>x!==d),m2=kinds.includes('variance')?(rpGoal(m)||M.find(x=>x!==m)):M.find(x=>x!==m),t=T&&T.uniq>1?T:null,out=[];
  const v=m?{y:m.name,agg:m.agg}:{y:null,agg:'count'};
  const put=(k,o)=>{const sp=k.length>6&&K2[k]||K2[k]?{type:'k2',k,wide:!!K2[k].wide,...o}:{type:k,...o};if(sp.type==='k2'?k2Valid(sp):specValid(sp))out.push(sp)};
  kinds.forEach(k=>{
    if(k==='kpiStrip') put('kpiStrip',{...v});
    else if(k==='trend'&&t) put('line',{x:t.name,...v,grain:'auto',wide:true});
    else if(k==='bar'&&d) put('bar',{x:d.name,...v});
    else if(k==='bar2'&&d2) put('bar',{x:d2.name,...v});
    else if(k==='share'&&d&&m&&m.agg==='sum') put('share',{x:d.name,y:m.name,agg:'sum'});
    else if(k==='heat'&&d&&d2) put('heat',{x:d.name,x2:d2.name,...v,wide:true});
    else if(k==='stack'&&d&&d2) put('stackC',{x:d.name,x2:d2.name,...v});
    else if(k==='pareto'&&d&&m) put('pareto',{x:d.name,y:m.name,agg:'sum'});
    else if(k==='cumul'&&t) put('cumul',{x:t.name,...v});
    else if(k==='yoy'&&t) put('yoy',{x:t.name,...v});
    else if(k==='box'&&d&&m) put('box',{x:d.name,y:m.name,agg:m.agg});
    else if(k==='hist'&&m) put('hist',{x:m.name});
    else if(k==='scatter'&&m&&m2) put('scatter',{x:m.name,y:m2.name});
    else if(k==='treemap'&&d&&m) put('treemap',{x:d.name,y:m.name,agg:'sum'});
    else if(k==='map'){const g=geoColumns()[0];if(g) put('map',{x:g.name,...v,wide:true})}
    else if(k==='waterfall'&&d&&m) put('waterfall',{x:d.name,y:m.name,agg:'sum'});
    else if(k==='variance'&&d&&m&&m2) put('variance',{x:d.name,y:m.name,y2:m2.name,agg:m.agg});
    else if(k==='regScatter'&&m&&m2) put('regScatter',{x:m.name,y:m2.name});
    else if(k==='control'&&t) put('control',{x:t.name,...v});
    else if(k==='bottleneck'&&d&&m) put('bottleneck',{x:d.name,y:m.name,agg:m.agg});
    else if(k==='spectrum'&&d) put('spectrum',{x:rpStatus(d).name,y:null,agg:'count'});
    else if(k==='gantt'){const Ts=STATE.columns.filter(c=>c.type==='date'&&c.uniq>1);if(d&&Ts.length>=2) put('gantt',{x:d.name,x2:Ts[0].name,x3:Ts[1].name})}
  });
  return out;
}
const DASHBOARDS=[
  {id:'genel',label:'Genel özet',m:'money',dr:'group',words:[],dims:[],kinds:['kpiStrip','trend','bar','share','heat']},
  {id:'yonetim',label:'Yönetim panosu',m:'money',dr:'group',words:['ciro','gelir','satis','tutar'],dims:['bolge','kategori'],kinds:['kpiStrip','trend','yoy','bar','pareto']},
  {id:'satis',label:'Satış panosu',m:'money',dr:'entity',words:['ciro','satis','gelir','tutar'],dims:['urun','kategori','musteri','bolge'],kinds:['kpiStrip','trend','bar','bar2','pareto','map']},
  {id:'finans',label:'Finans panosu',m:'money',dr:'group',words:['gider','maliyet','opex','kar','tutar'],dims:['kalem','hesap','departman','birim'],kinds:['kpiStrip','trend','waterfall','variance','cumul']},
  {id:'operasyon',label:'Operasyon panosu',m:'qty',dr:'group',words:['adet','miktar','sure','sevk'],dims:['depo','sube','magaza','hat'],kinds:['kpiStrip','trend','bar','box','heat']},
  {id:'ik',label:'İnsan kaynakları panosu',m:'level',dr:'group',words:['maas','ucret','yas','kidem'],dims:['departman','birim','unvan','cinsiyet'],kinds:['kpiStrip','bar','box','hist','share']},
  {id:'stok',label:'Stok panosu',m:'value',dr:'entity',words:['stok','adet','miktar','deger'],dims:['urun','kategori','depo'],kinds:['kpiStrip','treemap','pareto','bar','trend']},
  {id:'bolge',label:'Bölge panosu',m:'money',dr:'group',words:['ciro','satis','tutar'],dims:['bolge','sehir','il'],kinds:['kpiStrip','map','bar','stack','trend']}
];
const REPORTS=[
  {id:'yonetim',label:'Yönetim özeti'},{id:'aylik',label:'Aylık performans'},{id:'donem',label:'Dönem karşılaştırma'},{id:'enler',label:'En iyi ve en kötü'},
  {id:'kirilim',label:'Kırılım raporu'},{id:'ozet',label:'Özet tablo'},{id:'hedef',label:'Hedef ve gerçekleşen'},{id:'kalite',label:'Veri kalitesi'}
];
const REP={id:'yonetim'};
const UNDO={specs:null,note:''};
function renderUndo(){
  const box=$('undoBar');box.textContent='';box.hidden=!UNDO.specs;
  if(!UNDO.specs) return;
  box.append(el('span',{text:UNDO.note}),el('button',{class:'btn line',type:'button',text:'Önceki düzene dön',onclick:()=>{STATE.specs=UNDO.specs;UNDO.specs=null;markCustom();renderAll();renderUndo()}}),el('button',{class:'btn',type:'button',text:'Tamam',onclick:()=>{UNDO.specs=null;renderUndo()}}));
}
function repSections(id){
  if(['satis','finans','ik','stok','projerap','genelrap'].includes(id)) return repTopic(id);
  const {measures:M,dims:D,date:T}=rankColumns(),m=M[0],d=D[0],t=T&&T.uniq>1?T:null,mask=computeMask(null),sec=[];
  const v=m?{y:m.name,agg:m.agg}:{y:null,agg:'count'},chart=(h,sp,txt)=>sec.push({h,sp,txt}),text=(h,txt,table)=>sec.push({h,txt,table});
  const tot=m?overall(mask,m,m.agg):null,count=mask.reduce((a,b)=>a+b,0);
  if(id==='yonetim'){
    text('Özet',tt(`${fmtInt(count)} kayıt incelendi.`,`${fmtInt(count)} records reviewed.`)+`${m?` ${AGG_LABEL[m.agg]} ${m.name}: ${fmtVal(tot,m)}.`:''}`);
    if(t) chart('Gelişim',{type:'line',x:t.name,...v,grain:'auto',wide:true});
    if(d) chart(`${d.name} kırılımı`,{type:'bar',x:d.name,...v});
    if(d&&m) chart('Yoğunlaşma',{type:'k2',k:'pareto',x:d.name,y:m.name,agg:'sum',wide:true});
  }else if(id==='aylik'){
    if(!t) text('Uyarı','Bu rapor için tarih sütunu gerekir.');
    else{
      chart('Aylık seyir',{type:'line',x:t.name,...v,grain:'month',wide:true});
      chart('Yıllara göre aylar',{type:'k2',k:'yoy',x:t.name,...v,wide:true});
      const ts=timeSeries(mask,t,m,v.agg,'month');
      if(ts){const vals=seriesValues(ts,ts.groups,v.agg);text('Aylık tablo',null,tblOf(['Ay','Değer','Önceki aya göre'],ts.periods.map((p,i)=>[periodLabel(p,'month'),fmtVal(vals[i],m),i&&vals[i-1]?`${vals[i]>=vals[i-1]?'+':'-'}${pctS(nf2.format(Math.abs(vals[i]/vals[i-1]-1)*100))}`:''])))}
    }
  }else if(id==='donem'){
    if(!t) text('Uyarı','Bu rapor için tarih sütunu gerekir.');
    else{
      const by=new Map();
      for(let i=0;i<STATE.N;i++){if(!mask[i]||t.values[i]===null)continue;const y=new Date(t.values[i]).getUTCFullYear();if(!by.has(y))by.set(y,new Uint8Array(STATE.N));by.get(y)[i]=1}
      const ys=[...by.keys()].sort();
      if(ys.length<2) text('Uyarı','Karşılaştırma için en az iki yıl gerekir.');
      else{
        const a=ys[ys.length-2],b=ys[ys.length-1];
        text(`${a} ve ${b}`,'Son yıl tamamlanmamışsa kıyas eksik dönemi içerir.',tblOf(['Ölçü',String(a),String(b),'Değişim'],M.map(c=>{const x=overall(by.get(a),c,c.agg),y=overall(by.get(b),c,c.agg);return [`${AGG_LABEL[c.agg]} ${c.name}`,fmtVal(x,c),fmtVal(y,c),x?`${y>=x?'+':'-'}${pctS(nf2.format(Math.abs(y/x-1)*100))}`:'']})));
        chart('Aylık kıyas',{type:'k2',k:'yoy',x:t.name,...v,wide:true});
      }
    }
  }else if(id==='enler'){
    if(!d) text('Uyarı','Bu rapor için kategori sütunu gerekir.');
    else{
      const e=[...groupBy(mask,d.values,m,v.agg).entries()].map(([k,a])=>({k,v:finish(a,v.agg)})).filter(x=>x.v!==null).sort((a,b)=>b.v-a.v);
      text('En yüksek 10',null,tblOf([d.name,'Değer'],e.slice(0,10).map(x=>[x.k,fmtVal(x.v,m)])));
      text('En düşük 10',null,tblOf([d.name,'Değer'],e.slice(-10).reverse().map(x=>[x.k,fmtVal(x.v,m)])));
      chart('Sıralama',{type:'k2',k:'rank',x:d.name,...v});
    }
  }else if(id==='kirilim'){
    D.slice(0,4).forEach(c=>chart(`${c.name} kırılımı`,{type:'bar',x:c.name,...v}));
    if(D[0]&&D[1]) chart('Çapraz kırılım',{type:'heat',x:D[0].name,x2:D[1].name,...v,wide:true});
  }else if(id==='ozet'){
    if(!d) text('Uyarı','Bu rapor için kategori sütunu gerekir.');
    else text(`${d.name} özeti`,null,tblOf([d.name,'Kayıt',...M.slice(0,5).map(c=>`${AGG_LABEL[c.agg]} ${c.name}`)],[...groupBy(mask,d.values,null,'count').entries()].sort((a,b)=>b[1].rows-a[1].rows).slice(0,200).map(([k,a])=>{const sub=maskFor(mask,d,k);return [k,fmtInt(a.rows),...M.slice(0,5).map(c=>fmtVal(overall(sub,c,c.agg),c))]})));
  }else if(id==='hedef'){
    const a=M[0]||null,g=rpGoal(a);
    if(!g||!a) text('Uyarı','Bu rapor için ana ölçüyle birlikte ilerleyen bir plan, hedef ya da bütçe sütunu gerekir. Program bunu değerlerden arar; sütunun adı Hedef ya da Bütçe ise daha gevşek bir kontrolle de kabul eder.');
    else{
      chart('Gerçekleşme',{type:'k2',k:'kpiProg',y:a.name,y2:g.name,agg:a.agg});
      if(d){chart(`${d.name} bazında hedef`,{type:'k2',k:'bullet',x:d.name,y:a.name,y2:g.name,agg:a.agg});chart('Fark',{type:'k2',k:'variance',x:d.name,y:a.name,y2:g.name,agg:a.agg,wide:true})}
    }
  }else{
    text('Sütunlar',`${fmtInt(STATE.N)} satır, ${STATE.columns.length} sütun.`,tblOf(['Sütun','Tür','Boş','Boş %','Farklı değer','Hatalı'],STATE.columns.map(c=>[c.name,TYPE_LABEL[c.type]||c.type,fmtInt(c.missing||0),`${pctS(nf2.format((c.missing||0)/Math.max(STATE.N,1)*100))}`,fmtInt(c.uniq||0),fmtInt(c.invalid||0)])));
    if(STATE.notes&&STATE.notes.length) text('Notlar',STATE.notes.map(n=>`${n.k||''} ${n.t||''}`).join(' '));
  }
  return sec;
}
const repCharts=new Map();
function renderReports(){
  const box=$('repPanel');box.textContent='';
  repCharts.forEach(c=>c.destroy&&c.destroy());repCharts.clear();
  /* Alana bağlı olmayan düzen ve raporlar önde; alana özgü olanlar (satış, finans, İK...) açılır bölümde.
     Gereken sütunu veride olmayan rapor soluk gösterilir, yine seçilebilir. */
  const NEUTRAL_D=['genel','yonetim','operasyon','bolge'],NEUTRAL_R=['yonetim','aylik','donem','enler','kirilim','ozet','hedef','kalite','genelrap'];
  const dChip=d=>el('button',{class:'chip',type:'button',text:d.label,onclick:()=>{
      const list=recipeSpecs(d.words,d.dims,d.kinds,d.m,d.dr).map(mkSpec);
      if(!list.length){REP.note=`${d.label} için uygun sütun bulunamadı.`;renderReports();return}
      UNDO.specs=STATE.specs;UNDO.note=`${d.label} uygulandı.`;
      STATE.specs=list;markCustom();setMode('pano');renderUndo();
    }});
  const dOther=DASHBOARDS.filter(d=>!NEUTRAL_D.includes(d.id));
  const dash=el('div',{class:'repdash'},el('h3',{text:'Pano düzenleri'}),el('p',{class:'finding',text:'Seçince Pano sekmesi bu düzene geçer. Yalnız verinde karşılığı olan grafikler eklenir. Beğenmezsen panonun üstünden tek tıkla geri dönersin. Sütunlar değerlerden seçilir; sütun adları yalnız eşit adaylar arasında ipucu olur. Tek sayfalık yönetici özeti için Özet sekmesindeki Şablondan kur düğmesini kullan.'}),
    el('div',{class:'perfbar'},DASHBOARDS.filter(d=>NEUTRAL_D.includes(d.id)).map(dChip)),
    dOther.length?el('details',{class:'repmore'},el('summary',{text:tt(`Alana göre düzenler (${dOther.length})`,`Layouts by field (${dOther.length})`)}),el('div',{class:'perfbar'},dOther.map(dChip))):'');
  box.append(el('div',{class:'fxhead'},el('h2',{text:tt('Hazır düzenler','Ready layouts')}),el('div',{class:'fxtools'},el('button',{class:'btn line',type:'button',text:tt('Panoya dön','Back to dashboard'),onclick:()=>setMode('pano')}))),dash);
  if(REP.note) box.append(el('p',{class:'fxnote',text:REP.note}));
  const mask=computeMask(null),rep=REPORTS.find(r=>r.id===REP.id);
  const RC=rankColumns(),noGoal=!rpGoal((RC.measures||[])[0]||null),noDate=!(RC.date&&RC.date.uniq>1);
  const rChip=r=>{const need=r.id==='hedef'?noGoal:r.id==='aylik'||r.id==='donem'?noDate:false;
    return el('button',{class:'chip'+(r.id===REP.id?' on':'')+(need?' off':''),type:'button','aria-pressed':String(r.id===REP.id),title:need?tt('Bu veride gereken sütun yok; açarsan neyin eksik olduğunu söyler.','This data lacks a needed column; opening it says what is missing.'):'',text:r.label,onclick:()=>{REP.id=r.id;REP.note=null;renderReports()}})};
  const rOther=REPORTS.filter(r=>!NEUTRAL_R.includes(r.id)&&r.id!==REP.id);
  box.append(el('div',{class:'fxhead'},el('div',null,el('h3',{text:'Rapor'}),el('div',{class:'perfbar'},REPORTS.filter(r=>NEUTRAL_R.includes(r.id)||r.id===REP.id).map(rChip)),rOther.length?el('details',{class:'repmore'},el('summary',{text:tt(`Alana göre raporlar (${rOther.length})`,`Reports by field (${rOther.length})`)}),el('div',{class:'perfbar'},rOther.map(rChip))):''),
    el('div',{class:'fxtools'},el('button',{class:'btn line',type:'button',text:"Excel'e aktar",onclick:()=>repDownload(rep)}),el('button',{class:'btn main',type:'button',text:'Yazdır veya PDF kaydet',onclick:()=>{document.documentElement.classList.add('printrep');window.print();document.documentElement.classList.remove('printrep')}}))));
  const page=el('article',{class:'report',id:'repPage'},el('h1',{text:rep.label}),el('p',{class:'finding',text:`${STATE.fileName}. ${fmtDate(Date.now())} tarihinde oluşturuldu.`}));
  box.append(page);
  const todo=[];
  repSections(rep.id).forEach((sc,i)=>{
    page.append(el('h2',{text:sc.h}));
    if(sc.txt) page.append(el('p',{text:sc.txt}));
    if(sc.table) page.append(tableNode(sc.table));
    if(sc.sp){
      const valid=sc.sp.type==='k2'?k2Valid(sc.sp):specValid(sc.sp);
      if(!valid){page.append(el('p',{class:'finding',text:'Bu bölüm için uygun sütun yok.'}));return}
      const b=buildChart(sc.sp,mask,'rep'+i);
      if(b.finding) page.append(el('p',{text:b.finding}));
      if(b.empty){page.append(el('p',{class:'finding',text:'Gösterilecek veri yok.'}));return}
      if(b.legend) page.append(b.legend);
      page.append(b.node);
      if(b.draw) todo.push(['rep'+i,b.draw]);
    }
  });
  todo.forEach(([id,d])=>repCharts.set(id,d()));
}
function repDownload(rep){
  const sheets=[],mask=computeMask(null);
  repSections(rep.id).forEach(sc=>{
    let t=sc.table;
    if(!t&&sc.sp){const valid=sc.sp.type==='k2'?k2Valid(sc.sp):specValid(sc.sp);if(valid){const b=buildChart(sc.sp,mask,'repx');t=b.table||null}}
    if(t) sheets.push({name:trS(sc.h),aoa:[t.head.map(trS),...t.rows.map(r=>[trS(r[0]),...r.slice(1)])],widths:t.head.map(h=>Math.min(30,String(h).length+8))});
  });
  if(!sheets.length) sheets.push({name:tt('Rapor','Report'),aoa:[[trS(rep.label)],[trS('Tablo içeren bölüm yok.')]]});
  downloadBook(trS(rep.label),sheets);
}
