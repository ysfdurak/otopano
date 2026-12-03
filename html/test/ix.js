const {chromium}=require('playwright');const path=require('path');const fs=require('fs');
const FXD=path.join(__dirname,'fx2'),SHOT=path.join(__dirname,'shots');
(async()=>{
 const b=await chromium.launch();const ctx=await b.newContext({viewport:{width:1440,height:950},locale:'tr-TR',acceptDownloads:true});const page=await ctx.newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});
 const errs=[],net=[];page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});page.on('request',r=>{if(!/^(file|data|blob):/.test(r.url()))net.push(r.url())});
 await page.goto('file://'+path.join(__dirname,'..','dist','Otopano.html')+'#tumformuller');
 await page.click('#sample');await page.waitForTimeout(500);
 console.log('soru karti',await page.locator('.ixask h3').innerText());
 await page.screenshot({path:SHOT+'/ix_ask.png'});
 // Liste
 const cand=await page.evaluate(()=>{
   const all=allCandidates(),mask=computeMask(null);let bad=[],ok=0;
   const step=Math.max(1,Math.floor(all.length/400));
   for(let i=0;i<all.length;i+=step){const it=all[i];const t=buildChart(mkSpec({...it.s}),mask,'zz').title;if(t!==it.title&&!it.s.split)bad.push([it.title,t]);else ok++}
   const kinds={};all.forEach(x=>kinds[x.kind]=(kinds[x.kind]||0)+1);
   return {n:all.length,ok,bad:bad.slice(0,5),kinds,cols:STATE.columns.map(c=>c.name+':'+c.type+':'+c.agg)};
 });
 console.log('aday',JSON.stringify(cand));
 const cnt=()=>page.locator('#galCount').innerText();
 await page.click('#askBar button:has-text("Tüm grafikler")');await page.waitForTimeout(300);
 console.log('liste',await cnt(),'satir dom',await page.locator('.galrow').count());
 await page.screenshot({path:SHOT+'/gal1.png'});
 for(const t of ['bölge','bölge satış','bölgelere göre ortalama ciro','aylık','aylık ciro','pasta','ısı','qwerty']){
   await page.fill('#askInput',t);await page.waitForTimeout(170);
   console.log(' yaz',JSON.stringify(t),await cnt(),'odak',await page.evaluate(()=>document.activeElement.id));
 }
 await page.fill('#askInput','bölge');await page.waitForTimeout(170);
 await page.selectOption('.galfacets select[aria-label="Tür"]','bar');await page.waitForTimeout(120);console.log(' tur',await cnt());
 await page.selectOption('.galfacets select[aria-label="Hesap"]','mean');await page.waitForTimeout(120);console.log(' hesap',await cnt(),await page.locator('.galt').allInnerTexts());
 const exp=await page.evaluate(()=>{const f=filterCandidates(allCandidates(),'bölge',{kind:'bar',agg:'mean'});return f.map(x=>x.title)});console.log(' beklenen',exp);
 await page.click('.galrow button:has-text("Önizle")');await page.waitForTimeout(250);
 await page.screenshot({path:SHOT+'/gal2.png'});
 const p0=await page.locator('.panel').count();
 await page.click('.galrow button:has-text("Ekle")');await page.waitForTimeout(350);
 console.log(' ekle',p0,'->',await page.locator('.panel').count(),'dugme',await page.locator('.galrow button:has-text("Çıkar")').count());
 await page.click('.galrow button:has-text("Çıkar")');await page.waitForTimeout(350);
 console.log(' cikar',await page.locator('.panel').count());
 await page.click('.galfacets button:has-text("Süzgeçleri temizle")');await page.waitForTimeout(120);console.log(' temiz',await cnt());
 // Kaydirma
 await page.evaluate(()=>{const l=document.querySelector('.gallist');l.scrollTop=l.scrollHeight});await page.waitForTimeout(150);
 console.log(' son satir',await page.locator('.galt').last().innerText(),await page.evaluate(()=>allCandidates().at(-1).title));
 await page.click('#askBar button:has-text("Listeyi kapat")');await page.waitForTimeout(100);
 // Soru karti: tooltip basit, drill acik
 await page.selectOption('.ixask select >> nth=0','simple');await page.selectOption('.ixask select >> nth=2','bar');
 await page.click('.ixask button:has-text("Uygula")');await page.waitForTimeout(300);
 console.log('tip modlari',await page.evaluate(()=>[...new Set(STATE.specs.map(s=>ixOf(s).tip))]),'kart',await page.locator('.ixask').count());
 // Basit ipucu
 const hover=async()=>{
   const c=page.locator('.panel:has(h3:has-text("bazında")):not(:has(.legend)) canvas').first();await c.scrollIntoViewIfNeeded();
   const pt=await c.evaluate(cv=>{const ch=[...charts.values()].find(x=>x.canvas===cv);const e=ch.getDatasetMeta(0).data[0];const r=cv.getBoundingClientRect();return {x:r.left+e.x-8,y:r.top+e.y}});
   await page.mouse.move(pt.x,pt.y);await page.mouse.move(pt.x+1,pt.y);await page.waitForTimeout(150);
   const r=await page.evaluate(()=>{const t=$('chartTip');return t.hidden?null:{rows:t.querySelectorAll('.tr').length,sec:t.querySelectorAll('.ts').length,txt:t.innerText.slice(0,90)}});
   await page.mouse.move(5,5);await page.waitForTimeout(60);return r;
 };
 console.log('basit',JSON.stringify(await hover()));
 await page.evaluate(()=>{const d=document.querySelector('#panoTools .panoset');if(d&&!d.open)d.open=true});await page.click('#panoTools button:has-text("Etkileşimler")');await page.waitForTimeout(250);
 await page.screenshot({path:SHOT+'/ix_panel.png',fullPage:false});
 await page.selectOption('.ixbulk select[aria-label="Tooltip"]','rich');await page.waitForTimeout(250);
 console.log('ayrintili',JSON.stringify(await hover()));
 await page.selectOption('.ixbulk select[aria-label="Tooltip"]','off');await page.waitForTimeout(250);
 console.log('kapali',JSON.stringify(await hover()));
 await page.selectOption('.ixbulk select[aria-label="Tooltip"]','rich');await page.waitForTimeout(250);
 // Tek grafikte ayar
 const firstBar=page.locator('.ixt tbody tr:has(td:has-text("bazında"))').first();
 const barTitle=await firstBar.locator('td').nth(1).innerText();
 // Drillthrough: cubuk
 const dInfo=await page.evaluate(()=>{const s=STATE.specs.find(x=>x.type==='bar'&&!x.hidden);return {id:s.id,x:s.x,y:s.y,title:specTitle(s)}});
 const clickBar=async()=>{const pn=page.locator(`.panel[aria-label="${dInfo.title}"] canvas`);await pn.scrollIntoViewIfNeeded();
   const pt=await page.evaluate((id)=>{const ch=charts.get('c'+id);const e=ch.getDatasetMeta(0).data[0];const r=ch.canvas.getBoundingClientRect();return {x:r.left+e.x-10,y:r.top+e.y,label:ch.data.labels[0]}},dInfo.id);
   await page.mouse.click(pt.x,pt.y);await page.waitForTimeout(200);return pt.label};
 const lab=await clickBar();
 console.log('menu',await page.locator('#chartMenu').innerText());
 await page.screenshot({path:SHOT+'/ix_menu.png'});
 await page.click('#chartMenu button:has-text("Detaya git")');await page.waitForTimeout(250);
 const dr=await page.evaluate(([x,l])=>{const c=STATE.byName.get(x),m=computeMask(x);let n=0;for(let i=0;i<STATE.N;i++)if(m[i]&&c.values[i]===l)n++;
   const y=STATE.byName.get('Ciro (TL)');let s=0;for(let i=0;i<STATE.N;i++)if(m[i]&&c.values[i]===l&&y.values[i]!==null)s+=y.values[i];return {n,s:Math.round(s*100)/100,got:DRILL.idx.length,head:$('drillPanel').querySelector('h2').innerText,sub:$('drillPanel').querySelector('.finding').innerText,rows:$('drillPanel').querySelectorAll('tbody tr').length,sum:$('drillPanel').querySelector('.dsum').innerText.replace(/\n/g,' ')}},[dInfo.x,lab]);
 console.log('detay',JSON.stringify(dr));
 await page.screenshot({path:SHOT+'/ix_drill.png'});
 await page.click('#drillPanel th button >> nth=0');await page.waitForTimeout(100);await page.click('#drillPanel button:has-text("Sonraki")');await page.waitForTimeout(100);
 console.log('sayfa',await page.locator('#drillPanel .fxactions .finding').innerText());
 const [dl]=await Promise.all([page.waitForEvent('download'),page.click('#drillPanel button:has-text("Excel\'e aktar")')]);await dl.saveAs(path.join(__dirname,'drill_out.xlsx'));console.log('indirilen',dl.suggestedFilename());
 fs.writeFileSync(path.join(__dirname,'drill_exp.json'),JSON.stringify({n:dr.n,s:dr.s}));
 await page.click('#drillPanel button:has-text("Panoya dön")');await page.waitForTimeout(150);
 console.log('donus',await page.locator('#sheet').isVisible(),await page.locator('#drillPanel').isVisible());
 // Tek grafikte drill kapali: tiklama filtreler
 await firstBar.locator('input[aria-label="Drillthrough"]').first().count();
 await page.evaluate((id)=>{const s=STATE.specs.find(x=>x.id===id);ixSet(s,{drill:false});renderAll()},dInfo.id);await page.waitForTimeout(250);
 const lab2=await clickBar();console.log('drill kapali filtre',lab2,await page.evaluate(x=>[...(STATE.filters[x]||[])],dInfo.x),'menu',await page.locator('#chartMenu').isVisible());
 await page.evaluate(x=>{delete STATE.filters[x];renderAll()},dInfo.x);await page.waitForTimeout(200);
 // Cizgi, isi, hist, pay drill
 const others=await page.evaluate(async()=>{
   const add=o=>{const s=mkSpec(o);STATE.specs.unshift(s);return s};
   const out={};
   const mask=computeMask(null);
   const h=add({type:'heat',x:'Bölge',x2:'Kanal',y:'Ciro (TL)',agg:'sum',wide:true});
   const hi=add({type:'hist',x:'Adet'});
   const l=add({type:'line',x:'Tarih',y:'Ciro (TL)',agg:'sum',grain:'year',wide:true});
   const sh=add({type:'share',x:'Kanal',y:'Ciro (TL)',agg:'sum'});
   markCustom();renderAll();
   return {h:h.id,hi:hi.id,l:l.id,sh:sh.id};
 });
 await page.waitForTimeout(350);
 const cell=page.locator('table.heat tbody td').first();await cell.hover();await page.waitForTimeout(100);
 console.log('isi ipucu',(await page.locator('#chartTip').innerText()).replace(/\n/g,' '));
 await cell.click();await page.waitForTimeout(150);
 console.log('isi detay',await page.locator('#drillPanel h2').innerText(),await page.evaluate(()=>{const A=STATE.byName.get('Bölge'),B=STATE.byName.get('Kanal'),s=DRILL.label.match(/Bölge = (.*), Kanal = (.*)/);const m=computeMask(null);let n=0;for(let i=0;i<STATE.N;i++)if(m[i]&&A.values[i]===s[1]&&B.values[i]===s[2])n++;return [n,DRILL.idx.length]}));
 await page.click('#drillPanel button:has-text("Panoya dön")');await page.waitForTimeout(100);
 const lineCheck=await page.evaluate(id=>{const ch=charts.get('c'+id),e=ch.getDatasetMeta(0).data[0];const r=ch.canvas.getBoundingClientRect();return {x:r.left+e.x,y:r.top+e.y,label:ch.data.labels[0]}},others.l);
 await page.locator(`.panel canvas#c${others.l}`).scrollIntoViewIfNeeded();
 const lc2=await page.evaluate(id=>{const ch=charts.get('c'+id),e=ch.getDatasetMeta(0).data[0];const r=ch.canvas.getBoundingClientRect();return {x:r.left+e.x,y:r.top+e.y,label:ch.data.labels[0]}},others.l);
 await page.mouse.click(lc2.x,lc2.y);await page.waitForTimeout(150);
 console.log('cizgi detay',await page.locator('#drillPanel h2').innerText(),await page.evaluate(y=>{const T=STATE.byName.get('Tarih'),m=computeMask(null);let n=0;for(let i=0;i<STATE.N;i++)if(m[i]&&T.values[i]!==null&&new Date(T.values[i]).getUTCFullYear()===+y)n++;return [n,DRILL.idx.length]},lc2.label));
 await page.click('#drillPanel button:has-text("Panoya dön")');await page.waitForTimeout(100);
 await page.locator(`.panel canvas#c${others.hi}`).scrollIntoViewIfNeeded();
 const hc=await page.evaluate(id=>{const ch=charts.get('c'+id),meta=ch.getDatasetMeta(0).data;let k=meta.findIndex((_,i)=>ch.data.datasets[0].data[i]>0);const e=meta[k];const r=ch.canvas.getBoundingClientRect();return {x:r.left+e.x,y:r.top+e.y+2,n:ch.data.datasets[0].data[k]}},others.hi);
 await page.mouse.click(hc.x,hc.y);await page.waitForTimeout(150);
 console.log('hist detay',await page.locator('#drillPanel h2').innerText(),hc.n,await page.evaluate(()=>DRILL.idx.length));
 await page.click('#drillPanel button:has-text("Panoya dön")');await page.waitForTimeout(100);
 const seg=page.locator('.seglist > div').first();await seg.scrollIntoViewIfNeeded();await seg.hover();await page.waitForTimeout(100);console.log('pay ipucu',(await page.locator('#chartTip').innerText()).replace(/\n/g,' '));
 await seg.click();await page.waitForTimeout(150);await page.click('#chartMenu button:has-text("Detaya git")');await page.waitForTimeout(150);
 console.log('pay detay',await page.locator('#drillPanel h2').innerText(),await page.evaluate(()=>DRILL.idx.length));
 await page.click('#drillPanel button:has-text("Panoya dön")');await page.waitForTimeout(100);
 // Dilimleyici, KPI, yer imi
 await page.locator('#ixBar .ixgrid label:has-text("Kanal") input').first().check();await page.waitForTimeout(300);
 await page.locator('#ixBar .ixgrid label:has-text("Bölge") input').first().check();await page.waitForTimeout(300);
 console.log('dilimleyici',await page.locator('.slicer').count(),await page.locator('.slicer .chip').allInnerTexts());
 await page.click('.slicer .chip:has-text("Web")');await page.waitForTimeout(300);
 console.log(' filtre',await page.evaluate(()=>[...STATE.filters['Kanal']]),await page.locator('.kpi .v').first().innerText());
 await page.screenshot({path:SHOT+'/ix_slicer.png'});
 const kb=await page.locator('.kpi').count();
 await page.locator('#ixBar .ixgrid label:has-text("Adet") input').first().uncheck().catch(()=>{});await page.waitForTimeout(250);
 console.log('kpi',kb,'->',await page.locator('.kpi').count(),await page.locator('.kpi .l').allInnerTexts());
 // Yer imi
 const pin=await page.evaluate(()=>{const v=STATE.specs.filter(s=>!s.hidden);const a=v[0],b=v[1];ixSet(a,{bm:false});
   const name='G1';const list=bmList();list.push(captureBookmark(name));bmSave(list);a.hidden=true;b.hidden=true;delete STATE.filters['Kanal'];renderAll();
   applyBookmark(bmList().find(x=>x.name===name));
   return {aHidden:STATE.specs.find(s=>s.id===a.id).hidden,bHidden:STATE.specs.find(s=>s.id===b.id).hidden,f:[...(STATE.filters['Kanal']||[])]};
 });
 console.log('yer imi dahil degil kalir',JSON.stringify(pin),'cubuk',await page.locator('#bmBar .chip').allInnerTexts());
 await page.evaluate(()=>{STATE.ix.bmScope.filters=false;delete STATE.filters['Kanal'];const l=bmList();l.push(captureBookmark('G2'));bmSave(l);STATE.filters['Bölge']=new Set(['Ege']);renderAll();applyBookmark(bmList().find(x=>x.name==='G2'))});
 console.log('filtre kapsam disi',await page.evaluate(()=>Object.keys(STATE.filters)));
 // Kalicilik
 await page.reload();await page.click('#sample');await page.waitForTimeout(500);
 console.log('kalici',await page.locator('.ixask').count(),await page.locator('.slicer').count(),await page.locator('#bmBar .chip').count(),await page.evaluate(()=>STATE.specs.filter(s=>ixOf(s).bm===false).length));
 console.log('HATALAR',errs,'AG',net);
 await b.close();
})().catch(e=>{console.error(e);process.exit(1)});
