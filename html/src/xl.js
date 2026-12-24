'use strict';
/* Panoyu düzenlenebilir Excel grafikleriyle .xlsx olarak yazar. Grafik verileri Pano_Veri sayfasındadır. */
const XML_ESC=s=>String(s).replace(/&/g,'&amp;').replace(/</g,'&lt;').replace(/>/g,'&gt;').replace(/"/g,'&quot;');
const XL_COLORS=['2A78D6','EB6834','1BAF7A','EDA100','E87BA4','008300','6250D6','E34948'];
const xlRange=(sheet,c1,r1,c2,r2)=>`'${sheet}'!$${colLetter(c1)}$${r1+1}:$${colLetter(c2)}$${r2+1}`;
function strRef(f,vals){
  return `<c:strRef><c:f>${XML_ESC(f)}</c:f><c:strCache><c:ptCount val="${vals.length}"/>${vals.map((v,i)=>`<c:pt idx="${i}"><c:v>${XML_ESC(v)}</c:v></c:pt>`).join('')}</c:strCache></c:strRef>`;
}
function numRef(f,vals,fmt){
  const pts=vals.map((v,i)=>typeof v==='number'?`<c:pt idx="${i}"><c:v>${v}</c:v></c:pt>`:'').join('');
  return `<c:numRef><c:f>${XML_ESC(f)}</c:f><c:numCache><c:formatCode>${XML_ESC(fmt||'General')}</c:formatCode><c:ptCount val="${vals.length}"/>${pts}</c:numCache></c:numRef>`;
}
const lineSp=(hex,w)=>`<c:spPr><a:ln w="${w}" cap="rnd"><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill><a:round/></a:ln></c:spPr>`;
const fillSp=hex=>`<c:spPr><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill></c:spPr>`;
const noLineSp='<c:spPr><a:ln><a:noFill/></a:ln></c:spPr>';
const gridSp='<c:majorGridlines><c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="E1E0D9"/></a:solidFill></a:ln></c:spPr></c:majorGridlines>';
/* clean: yönetici özeti grafiği. Çerçeve, kılavuz ve değer ekseni yok (sayı etikette yazar), başlık solda. */
const XL_CLEAN_TX=(sz,hex,b)=>`<c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="${sz}" b="${b?1:0}"><a:solidFill><a:srgbClr val="${hex}"/></a:solidFill></a:defRPr></a:pPr><a:endParaRPr lang="tr-TR"/></a:p></c:txPr>`;
function chartClean(x,title){
  return x.replace(title,title.replace('<c:overlay','<c:layout><c:manualLayout><c:xMode val="edge"/><c:yMode val="edge"/><c:x val="0.01"/><c:y val="0.02"/></c:manualLayout></c:layout><c:overlay').replace(/<c:txPr>[\s\S]*?<\/c:txPr>/,XL_CLEAN_TX(1200,'1F2D3A',1)))
    .replace(/<c:valAx>[\s\S]*?<\/c:valAx>/g,v=>v.replace('<c:delete val="0"/>','<c:delete val="1"/>').replace(/<c:majorGridlines>[\s\S]*?<\/c:majorGridlines>/,''))
    .replace(/<c:catAx>[\s\S]*?<\/c:catAx>/,v=>(v.includes('<c:spPr>')?v:v.replace('<c:crossAx',`<c:spPr><a:ln w="9525"><a:solidFill><a:srgbClr val="C5CFD6"/></a:solidFill></a:ln></c:spPr><c:crossAx`)).replace('<c:crossAx',XL_CLEAN_TX(900,'1F2D3A')+'<c:crossAx'))
    .replace('<c:symbol val="none"/>','<c:symbol val="circle"/><c:size val="5"/><c:spPr><a:solidFill><a:srgbClr val="2A78D6"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr>')
    .replace('<a:ln w="9525"><a:solidFill><a:srgbClr val="E1E0D9"/></a:solidFill></a:ln></c:spPr></c:chartSpace>','<a:ln><a:noFill/></a:ln></c:spPr></c:chartSpace>');
}
function titleXml(t,ref){
  /* ref: başlık hücreden gelir (ör. ölçek birimi formülle eklenir); yazı biçimi txPr ile */
  if(ref) return `<c:title><c:tx>${strRef(ref,[t])}</c:tx><c:overlay val="0"/><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1200" b="1"/></a:pPr><a:endParaRPr lang="tr-TR"/></a:p></c:txPr></c:title>`;
  return `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="1200" b="1"/></a:pPr><a:r><a:rPr lang="tr-TR" sz="1200" b="1"/><a:t>${XML_ESC(t)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
}
function axTitle(t){
  return `<c:title><c:tx><c:rich><a:bodyPr/><a:lstStyle/><a:p><a:r><a:rPr lang="tr-TR" sz="900"/><a:t>${XML_ESC(t)}</a:t></a:r></a:p></c:rich></c:tx><c:overlay val="0"/></c:title>`;
}
/* Veri etiketleri: kısa sayı biçimi ve küçük yazı; pos 't' çizgide noktanın üstü */
function xlDLbls(ch,pos){
  return `<c:dLbls>${ch.lblFmt?`<c:numFmt formatCode="${XML_ESC(ch.lblFmt)}" sourceLinked="0"/>`:''}<c:spPr><a:noFill/><a:ln><a:noFill/></a:ln></c:spPr><c:txPr><a:bodyPr/><a:lstStyle/><a:p><a:pPr><a:defRPr sz="900"/></a:pPr><a:endParaRPr lang="tr-TR"/></a:p></c:txPr>${pos?`<c:dLblPos val="${pos}"/>`:''}<c:showLegendKey val="0"/><c:showVal val="1"/><c:showCatName val="0"/><c:showSerName val="0"/><c:showPercent val="0"/><c:showBubbleSize val="0"/></c:dLbls>`;
}
function chartXml(ch){
  if(ch.clean) return chartClean(chartXml({...ch,clean:0}),titleXml(ch.title,ch.titleRef));
  /* ch: {kind,title,sheet,cats,catRef,series:[{name,nameRef,values,ref,xRef,xs}],fmt} */
  let plot='',axes='';
  if(ch.kind==='bar'||ch.kind==='column'){
    const horizontal=ch.kind==='bar';
    /* Excel yakın değerlerde ekseni sıfırdan başlatmaz; 95 ile 100 yarı yarıya görünür. Eksi değer yoksa alt sınır 0 yazılır. */
    const sifir=ch.zero||(ch.zero===undefined&&ch.series.every(s=>s.values&&s.values.some(v=>v>0)&&s.values.every(v=>!(v<0))))?'<c:min val="0"/>':'';
    const sers=ch.series.map((s,i)=>`<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${strRef(s.nameRef,[s.name])}</c:tx>${fillSp(XL_COLORS[i%8])}<c:invertIfNegative val="0"/>`+
      (ch.labels?xlDLbls(ch,''):'')+
      `<c:cat>${strRef(ch.catRef,ch.cats)}</c:cat><c:val>${numRef(s.ref,s.values,ch.fmt)}</c:val></c:ser>`).join('');
    plot=`<c:barChart><c:barDir val="${horizontal?'bar':'col'}"/><c:grouping val="clustered"/><c:varyColors val="0"/>${sers}<c:gapWidth val="${ch.gap===undefined?45:ch.gap}"/><c:axId val="111"/><c:axId val="222"/></c:barChart>`;
    axes=`<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="${horizontal?'maxMin':'minMax'}"/></c:scaling><c:delete val="0"/><c:axPos val="${horizontal?'l':'b'}"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>${noLineSp.replace('<a:noFill/>','<a:solidFill><a:srgbClr val="C3C2B7"/></a:solidFill>')}<c:crossAx val="222"/><c:crosses val="autoZero"/><c:auto val="1"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`+
      `<c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/>${sifir}</c:scaling><c:delete val="${horizontal?1:0}"/><c:axPos val="${horizontal?'b':'l'}"/>${horizontal?'':gridSp}<c:numFmt formatCode="${XML_ESC(ch.fmt||'General')}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${noLineSp}<c:crossAx val="111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
  }else if(ch.kind==='line'){
    const sers=ch.series.map((s,i)=>`<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${strRef(s.nameRef,[s.name])}</c:tx>${lineSp(XL_COLORS[i%8],22225)}<c:marker><c:symbol val="none"/></c:marker>${ch.labels&&i===0?xlDLbls(ch,'t'):''}<c:cat>${strRef(ch.catRef,ch.cats)}</c:cat><c:val>${numRef(s.ref,s.values,ch.fmt)}</c:val><c:smooth val="0"/></c:ser>`).join('');
    plot=`<c:lineChart><c:grouping val="standard"/><c:varyColors val="0"/>${sers}<c:marker val="1"/><c:axId val="111"/><c:axId val="222"/></c:lineChart>`;
    axes=`<c:catAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/><c:numFmt formatCode="General" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:crossAx val="222"/><c:crosses val="autoZero"/><c:auto val="0"/><c:lblAlgn val="ctr"/><c:lblOffset val="100"/><c:noMultiLvlLbl val="0"/></c:catAx>`+
      `<c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>${gridSp}<c:numFmt formatCode="${XML_ESC(ch.fmt||'General')}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="nextTo"/>${noLineSp}<c:crossAx val="111"/><c:crosses val="autoZero"/><c:crossBetween val="between"/></c:valAx>`;
  }else{
    const sers=ch.series.map((s,i)=>`<c:ser><c:idx val="${i}"/><c:order val="${i}"/><c:tx>${strRef(s.nameRef,[s.name])}</c:tx><c:spPr><a:ln w="19050"><a:noFill/></a:ln></c:spPr><c:marker><c:symbol val="circle"/><c:size val="5"/><c:spPr><a:solidFill><a:srgbClr val="${XL_COLORS[i%8]}"/></a:solidFill><a:ln><a:noFill/></a:ln></c:spPr></c:marker><c:xVal>${numRef(s.xRef,s.xs,ch.xFmt)}</c:xVal><c:yVal>${numRef(s.ref,s.values,ch.fmt)}</c:yVal><c:smooth val="0"/></c:ser>`).join('');
    plot=`<c:scatterChart><c:scatterStyle val="lineMarker"/><c:varyColors val="0"/>${sers}<c:axId val="111"/><c:axId val="222"/></c:scatterChart>`;
    axes=`<c:valAx><c:axId val="111"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="b"/>${axTitle(ch.xName||'')}<c:numFmt formatCode="${XML_ESC(ch.xFmt||'General')}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/><c:crossAx val="222"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`+
      `<c:valAx><c:axId val="222"/><c:scaling><c:orientation val="minMax"/></c:scaling><c:delete val="0"/><c:axPos val="l"/>${gridSp}${axTitle(ch.yName||'')}<c:numFmt formatCode="${XML_ESC(ch.fmt||'General')}" sourceLinked="0"/><c:majorTickMark val="none"/><c:minorTickMark val="none"/><c:tickLblPos val="low"/>${noLineSp}<c:crossAx val="111"/><c:crosses val="autoZero"/><c:crossBetween val="midCat"/></c:valAx>`;
  }
  const legend=ch.series.length>1?'<c:legend><c:legendPos val="t"/><c:overlay val="0"/></c:legend>':'';
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<c:chartSpace xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships"><c:roundedCorners val="0"/><c:chart>${titleXml(ch.title,ch.titleRef)}<c:autoTitleDeleted val="0"/><c:plotArea><c:layout/>${plot}${axes}</c:plotArea>${legend}<c:plotVisOnly val="${ch.showHidden?0:1}"/><c:dispBlanksAs val="gap"/></c:chart><c:spPr><a:solidFill><a:srgbClr val="FFFFFF"/></a:solidFill><a:ln w="9525"><a:solidFill><a:srgbClr val="E1E0D9"/></a:solidFill></a:ln></c:spPr></c:chartSpace>`;
}
function drawingXml(anchors){
  const body=anchors.map((a,i)=>`<xdr:twoCellAnchor><xdr:from><xdr:col>${a.c1}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${a.r1}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:from><xdr:to><xdr:col>${a.c2}</xdr:col><xdr:colOff>0</xdr:colOff><xdr:row>${a.r2}</xdr:row><xdr:rowOff>0</xdr:rowOff></xdr:to><xdr:graphicFrame macro=""><xdr:nvGraphicFramePr><xdr:cNvPr id="${i+2}" name="Grafik ${i+1}"/><xdr:cNvGraphicFramePr/></xdr:nvGraphicFramePr><xdr:xfrm><a:off x="0" y="0"/><a:ext cx="0" cy="0"/></xdr:xfrm><a:graphic><a:graphicData uri="http://schemas.openxmlformats.org/drawingml/2006/chart"><c:chart xmlns:c="http://schemas.openxmlformats.org/drawingml/2006/chart" r:id="rId${i+1}"/></a:graphicData></a:graphic></xdr:graphicFrame><xdr:clientData/></xdr:twoCellAnchor>`).join('');
  return `<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<xdr:wsDr xmlns:xdr="http://schemas.openxmlformats.org/drawingml/2006/spreadsheetDrawing" xmlns:a="http://schemas.openxmlformats.org/drawingml/2006/main" xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships">${body}</xdr:wsDr>`;
}
const excelFmtFor=col=>{
  if(!col||!col.unit) return '#,##0';
  if(col.unit==='%') return '#,##0.0"%"';
  return `#,##0 "${col.unit}"`;
};
/* Ekrandaki metin sözlükten geçer; Excel'e giden başlık, eksen ve etiketler de aynı sözlükten geçmeli (sütun ve kategori adları çevrilmez) */
const xlTr=x=>{
  if(LANG!=='en') return x;
  const y={...x};['catName','xName','yName','rowName','colName'].forEach(k=>{if(typeof y[k]==='string')y[k]=trS(y[k])});
  if(y.labels) y.labels=y.labels.map(l=>trS(String(l)));
  if(y.series) y.series=y.series.map(s=>({...s,name:trS(s.name)}));
  return y;
};
function dashboardModel(){
  const mask=computeMask(null);
  const items=[];
  STATE.specs.filter(s=>!s.hidden).forEach(s=>{
    try{
      const b=buildChart(s,mask,'xl'+s.id);
      if(!b.empty&&b.xl) items.push({spec:s,title:trS(b.title),finding:trS(b.finding||''),xl:xlTr(b.xl),wide:!!s.wide});
    }catch(e){console.error(e)}
  });
  return {mask,items};
}
function filterText(){
  const parts=[];
  Object.entries(STATE.filters).forEach(([k,s])=>{if(s.size)parts.push(`${k}: ${[...s].join(', ')}`)});
  if(STATE.datePreset!=='all') parts.push(tt(`Tarih: ${STATE.dateFrom?fmtDate(STATE.dateFrom):'başlangıç'} – ${STATE.dateTo?fmtDate(STATE.dateTo):'son'}`,`Date: ${STATE.dateFrom?fmtDate(STATE.dateFrom):'start'} – ${STATE.dateTo?fmtDate(STATE.dateTo):'end'}`));
  return parts.length?tt('Filtre','Filter')+`: ${parts.join('; ')}`:tt('Filtre yok, tüm veri.','No filter, all data.');
}
async function exportDashboardXlsx(){
  const wb=buildWorkbook();
  const {mask,items}=dashboardModel();
  const DATA=tt('Pano_Veri','Dashboard_Data'),PANO=tt('Pano','Dashboard');
  const used=new Set(wb.SheetNames.map(n=>n.toLocaleLowerCase('tr')));
  if(used.has(PANO.toLocaleLowerCase('tr'))||used.has(DATA.toLocaleLowerCase('tr'))) throw new Error(tt('Veri sayfalarından biri Pano adını kullanıyor.','One of the data sheets is already named Dashboard.'));
  const d={},p={};
  const set=(ws,r,c,cell)=>{ws[XLSX.utils.encode_cell({r,c})]=cell};
  const num=(v,z)=>typeof v==='number'?(z?{t:'n',v,z}:{t:'n',v}):null;
  let row=0;
  const charts=[],anchors=[],heatRanges=[];
  let drow=0;
  /* Başlık ve KPI */
  set(p,0,1,{t:'s',v:`${tt('Pano','Dashboard')}: ${STATE.fileName}`});
  set(p,1,1,{t:'s',v:filterText()});
  const {measures:M}=rankColumns();
  const tiles=M.slice(0,3).map(c=>({l:`${AGG_LABEL[c.agg]} ${c.name}`,v:overall(mask,c,c.agg),z:excelFmtFor(c)}));
  tiles.push({l:tt('Kayıt sayısı','Record count'),v:mask.reduce((a,b)=>a+b,0),z:'#,##0'});
  tiles.forEach((t,i)=>{set(p,3,1+i*4,{t:'s',v:t.l});const c=num(t.v,t.z);if(c)set(p,4,1+i*4,c)});
  let top=6,col=0;
  const W=8,H=17;
  const place=(wide)=>{
    if(wide&&col===1){top+=H+1;col=0}
    const a=wide?{c1:1,c2:1+W*2+1,r1:top,r2:top+H}:{c1:1+col*(W+1),c2:1+col*(W+1)+W,r1:top,r2:top+H};
    if(wide){top+=H+1;col=0}
    else if(col===1){col=0;top+=H+1}
    else col=1;
    return a;
  };
  const heatQueue=[];
  items.forEach(it=>{
    const x=it.xl;
    if(x.kind==='heat'){heatQueue.push(it);return}
    set(d,drow,0,{t:'s',v:it.title});
    const hdr=drow+1;
    const first=hdr+1;
    if(x.kind==='scatter'){
      let c0=0;const series=[];
      x.series.forEach(s=>{
        set(d,hdr,c0,{t:'s',v:x.xName});set(d,hdr,c0+1,{t:'s',v:s.name});
        s.points.forEach((pt,i)=>{const a=num(pt.x,x.xFmt),b=num(pt.y,x.yFmt);if(a)set(d,first+i,c0,a);if(b)set(d,first+i,c0+1,b)});
        const last=first+Math.max(s.points.length-1,0);
        series.push({name:s.name,nameRef:xlRange(DATA,c0+1,hdr,c0+1,hdr),values:s.points.map(q=>q.y),xs:s.points.map(q=>q.x),ref:xlRange(DATA,c0+1,first,c0+1,last),xRef:xlRange(DATA,c0,first,c0,last)});
        c0+=3;
      });
      charts.push({kind:'scatter',title:it.title,series,fmt:x.yFmt,xFmt:x.xFmt,xName:x.xName,yName:x.yName});
      drow=first+Math.max(enBuyuk(x.series.map(s=>s.points.length)),1)+1;
    }else{
      set(d,hdr,0,{t:'s',v:x.catName||''});
      x.series.forEach((s,k)=>set(d,hdr,k+1,{t:'s',v:s.name}));
      x.labels.forEach((l,i)=>{
        set(d,first+i,0,{t:'s',v:String(l)});
        x.series.forEach((s,k)=>{const c=num(s.values[i],x.fmt);if(c)set(d,first+i,k+1,c)});
      });
      const last=first+Math.max(x.labels.length-1,0);
      charts.push({kind:x.kind,title:it.title,cats:x.labels.map(String),catRef:xlRange(DATA,0,first,0,last),fmt:x.fmt,labels:x.kind==='bar',gap:x.gap,
        series:x.series.map((s,k)=>({name:s.name,nameRef:xlRange(DATA,k+1,hdr,k+1,hdr),values:s.values,ref:xlRange(DATA,k+1,first,k+1,last)}))});
      drow=first+x.labels.length+1;
    }
    anchors.push(place(it.wide));
  });
  if(col===1){top+=H+1;col=0}
  /* Isı tabloları: panoda hücre olarak, renk ölçeğiyle */
  heatQueue.forEach(it=>{
    const x=it.xl;
    set(p,top,1,{t:'s',v:it.title});
    const r0=top+1;
    set(p,r0,1,{t:'s',v:`${trS(x.rowName)} / ${trS(x.colName)}`});
    x.cols.forEach((c,j)=>set(p,r0,2+j,{t:'s',v:String(c)}));
    x.rows.forEach((rn,i)=>{
      set(p,r0+1+i,1,{t:'s',v:String(rn)});
      x.cols.forEach((c,j)=>{const cell=num(x.value(rn,c),x.fmt);if(cell)set(p,r0+1+i,2+j,cell)});
    });
    heatRanges.push(XLSX.utils.encode_range({s:{r:r0+1,c:2},e:{r:r0+x.rows.length,c:1+x.cols.length}}));
    top=r0+x.rows.length+2;
  });
  p['!ref']=XLSX.utils.encode_range({s:{r:0,c:0},e:{r:top+1,c:1+W*2+1}});
  p['!cols']=[{wch:2},...Array.from({length:W*2+2},()=>({wch:11}))];
  d['!ref']=XLSX.utils.encode_range({s:{r:0,c:0},e:{r:Math.max(drow,1),c:12}});
  d['!cols']=[{wch:28},...Array.from({length:12},()=>({wch:14}))];
  XLSX.utils.book_append_sheet(wb,p,PANO);
  XLSX.utils.book_append_sheet(wb,d,DATA);
  /* Pano ilk sayfa olsun */
  wb.SheetNames=[PANO,...wb.SheetNames.filter(n=>n!==PANO&&n!==DATA),DATA];
  const raw=XLSX.write(wb,{bookType:'xlsx',type:'array',compression:false,cellStyles:false});
  const out=attachCharts(new Uint8Array(raw),wb,PANO,charts,anchors,heatRanges);
  const blob=new Blob([out],{type:'application/vnd.openxmlformats-officedocument.spreadsheetml.sheet'});
  const url=URL.createObjectURL(blob);
  const a=el('a',{download:safeName((STATE.fileName||'Otopano').replace(/\.[^.]+$/,''))+tt('-pano.xlsx','-dashboard.xlsx'),href:url});
  document.body.append(a);a.click();a.remove();setTimeout(()=>URL.revokeObjectURL(url),3000);
  return {charts:charts.length,heat:heatRanges.length};
}
/* SheetJS çıktısına grafik parçalarını ekler */
function attachCharts(bytes,wb,panoName,charts,anchors,heatRanges){
  const CFB=XLSX.CFB;
  const cfb=CFB.read(bytes,{type:'array'});
  const enc=new TextEncoder(),dec=new TextDecoder();
  const norm=x=>x.replace(/^Root Entry\//,'').replace(/^\/+/,'');
  const entry=n=>{const i=cfb.FullPaths.findIndex(x=>norm(x)===n);return i<0?null:cfb.FileIndex[i]};
  const get=n=>{const e=entry(n);if(!e) throw new Error(tt('Dosya parçası bulunamadı','A part of the file is missing')+': '+n);return dec.decode(e.content)};
  const put=(n,s)=>{
    const e=entry(n);
    if(e) e.content=enc.encode(s);
    else CFB.utils.cfb_add(cfb,'/'+n,enc.encode(s));
  };
  /* Pano sayfasının dosyası */
  const wbRels=get('xl/_rels/workbook.xml.rels');
  const wbXml=get('xl/workbook.xml');
  const sm=wbXml.match(new RegExp(`<sheet [^>]*name="${panoName}"[^>]*>`));
  const rid=sm[0].match(/r:id="([^"]+)"/)[1];
  const target=wbRels.match(new RegExp(`<Relationship [^>]*Id="${rid}"[^>]*>`))[0].match(/Target="([^"]+)"/)[1].replace(/^\/?xl\//,'');
  const sheetPath='xl/'+target;
  const sheetFile=sheetPath.split('/').pop();
  let sx=get(sheetPath);
  sx=sx.replace(/<sheetView /,'<sheetView showGridLines="0" ');
  let insert='';
  heatRanges.forEach((rg,i)=>{
    insert+=`<conditionalFormatting sqref="${rg}"><cfRule type="colorScale" priority="${i+1}"><colorScale><cfvo type="min"/><cfvo type="max"/><color rgb="FFCDE2FB"/><color rgb="FF256ABF"/></colorScale></cfRule></conditionalFormatting>`;
  });
  /* Excel öğe sırasına duyarlıdır: renk ölçeği sheetData'dan hemen sonra gelir */
  sx=sx.replace('</sheetData>','</sheetData>'+insert);
  if(charts.length){
    if(!/xmlns:r=/.test(sx)) sx=sx.replace('<worksheet ','<worksheet xmlns:r="http://schemas.openxmlformats.org/officeDocument/2006/relationships" ');
    sx=sx.replace('</worksheet>','<drawing r:id="rIdPano1"/></worksheet>');
    put('xl/worksheets/_rels/'+sheetFile+'.rels',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships"><Relationship Id="rIdPano1" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/drawing" Target="../drawings/drawing1.xml"/></Relationships>`);
    put('xl/drawings/drawing1.xml',drawingXml(anchors));
    put('xl/drawings/_rels/drawing1.xml.rels',`<?xml version="1.0" encoding="UTF-8" standalone="yes"?>\n<Relationships xmlns="http://schemas.openxmlformats.org/package/2006/relationships">${charts.map((_,i)=>`<Relationship Id="rId${i+1}" Type="http://schemas.openxmlformats.org/officeDocument/2006/relationships/chart" Target="../charts/chart${i+1}.xml"/>`).join('')}</Relationships>`);
    charts.forEach((c,i)=>put(`xl/charts/chart${i+1}.xml`,chartXml(c)));
    let ct=get('[Content_Types].xml');
    const add=`<Override PartName="/xl/drawings/drawing1.xml" ContentType="application/vnd.openxmlformats-officedocument.drawing+xml"/>`+charts.map((_,i)=>`<Override PartName="/xl/charts/chart${i+1}.xml" ContentType="application/vnd.openxmlformats-officedocument.drawingml.chart+xml"/>`).join('');
    ct=ct.replace('</Types>',add+'</Types>');
    put('[Content_Types].xml',ct);
  }
  put(sheetPath,sx);
  return new Uint8Array(CFB.write(cfb,{fileType:'zip',type:'array'}));
}
