const {chromium}=require('playwright');const path=require('path');const fs=require('fs');
const FX=path.join(__dirname,'fx2'),SHOT=path.join(__dirname,'shots');
(async()=>{
 const b=await chromium.launch();const page=await (await b.newContext({viewport:{width:1440,height:950},locale:'tr-TR',acceptDownloads:true})).newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});
 const errs=[],net=[];page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});page.on('request',r=>{if(!/^(file|data|blob):/.test(r.url()))net.push(r.url())});
 await page.goto('file://'+path.join(__dirname,'..','dist','Otopano.html')+'#tumformuller');
 await page.click('#sample');await page.waitForTimeout(500);
 // İpucu: Bölge çubuğu
 const pos=await page.evaluate(()=>{const c=[...charts.values()].find(x=>x.config.type==='bar'&&x.options.indexAxis==='y');c.canvas.scrollIntoView({block:'center'});const e=c.getDatasetMeta(0).data[1];const r=c.canvas.getBoundingClientRect();return {x:r.left+e.base+(e.x-e.base)/2,y:r.top+e.y,label:c.data.labels[1],v:c.data.datasets[0].data[1]}});
 await page.mouse.move(pos.x,pos.y);await page.waitForTimeout(250);
 console.log('ipucu',pos.label,pos.v,JSON.stringify(await page.locator('#chartTip').innerText()));
 await page.screenshot({path:SHOT+'/tip.png'});
 const expect=await page.evaluate(k=>{const col=STATE.byName.get('Bölge');const m=computeMask('Bölge');const sub=maskFor(m,col,k);const A=STATE.byName.get('Adet'),F=STATE.byName.get('Birim Fiyat (TL)');return [fmtVal(overall(sub,A,'sum'),A),fmtVal(overall(sub,F,'mean'),F),sub.reduce((a,b)=>a+b,0)]},pos.label);
 console.log('beklenen',expect);
 // Çizgi ipucu
 const lp=await page.evaluate(()=>{const c=[...charts.values()].find(x=>x.config.type==='line');c.canvas.scrollIntoView({block:'center'});const e=c.getDatasetMeta(0).data[5];const r=c.canvas.getBoundingClientRect();return {x:r.left+e.x,y:r.top+e.y}});
 await page.mouse.move(lp.x,lp.y);await page.waitForTimeout(250);
 console.log('cizgi',JSON.stringify(await page.locator('#chartTip').innerText()));
 await page.mouse.move(5,5);await page.waitForTimeout(100);
 console.log('gizlendi',await page.locator('#chartTip').isHidden());
 // Gizle / geri getir
 const total=await page.locator('.panel').count();
 await page.locator('.panel').first().locator('button:has-text("Kaldır")').click();await page.waitForTimeout(150);
 console.log('kaldir',total,'->',await page.locator('.panel').count(),await page.locator('#panoTools summary').first().innerText());
 await page.click('button:has-text("Kaldırılan grafiği geri getir")');await page.waitForTimeout(150);console.log('geri',await page.locator('.panel').count());
 await page.evaluate(()=>{const d=document.querySelector('#panoTools .panoset');if(d&&!d.open)d.open=true});await page.locator('#panoTools .panoset-pop details.f>summary').first().click();await page.waitForTimeout(60);
 console.log('liste',await page.locator('#panoTools .panoset-pop details[open] label').count());
 await page.locator('#panoTools .panoset-pop details[open] label input').nth(2).uncheck();await page.waitForTimeout(150);
 await page.locator('#panoTools .panoset-pop details[open] label input').nth(3).uncheck();await page.waitForTimeout(150);
 console.log('iki gizli',await page.locator('.panel').count());
 await page.keyboard.press('Escape');
 // Yer imi
 await page.evaluate(()=>{STATE.filters={'Bölge':new Set(['Marmara'])};renderAll()});await page.waitForTimeout(150);
 await page.evaluate(()=>{const d=document.querySelector('#panoTools .panoset');if(d&&!d.open)d.open=true});await page.locator('#panoTools summary:has-text("Yer imleri")').click();await page.waitForTimeout(40);
 await page.locator('input[aria-label="Yer imi adı"]').fill('Marmara görünümü');await page.locator('#panoTools button:has-text("Ekle")').click();await page.waitForTimeout(80);
 await page.keyboard.press('Escape');
 await page.evaluate(()=>{STATE.filters={};STATE.specs.forEach(s=>s.hidden=false);STATE.dateFrom=STATE.dateTo=null;STATE.datePreset='all';renderAll()});await page.waitForTimeout(150);
 const q=()=>page.evaluate(()=>[Object.keys(STATE.filters),computeMask(null).reduce((a,b)=>a+b,0),document.querySelectorAll('.panel').length]);
 console.log('temiz',await q());
 await page.evaluate(()=>{const d=document.querySelector('#panoTools .panoset');if(d&&!d.open)d.open=true});await page.locator('#panoTools summary:has-text("Yer imleri")').click();await page.waitForTimeout(40);
 await page.locator('input[aria-label="Yer imi adı"]').fill('Tümü');await page.locator('#panoTools button:has-text("Ekle")').click();await page.waitForTimeout(80);
 await page.locator('.bmrow button.preset',{hasText:'Marmara'}).click();await page.waitForTimeout(150);
 console.log('yer imi',await q());
 await page.keyboard.press('Escape');
 await page.click('button:has-text("Sonraki görünüm")');await page.waitForTimeout(150);console.log('sonraki',await q());
 await page.reload();await page.click('#sample');await page.waitForTimeout(400);
 console.log('kalici',await page.evaluate(()=>bmList().map(x=>x.name)));
 await page.evaluate(()=>{const d=document.querySelector('#panoTools .panoset');if(d&&!d.open)d.open=true});await page.locator('#panoTools summary:has-text("Yer imleri")').click();await page.locator('.bmrow button.preset',{hasText:'Marmara'}).click();await page.waitForTimeout(150);await page.keyboard.press('Escape');
 console.log('kalici uygula',await q());
 await page.screenshot({path:SHOT+'/bm.png'});
 // Excel: filtreli
 const exp=await page.evaluate(()=>{const{items}=dashboardModel();const pick=items.map(it=>({t:it.title,k:it.xl.kind,labels:it.xl.labels?it.xl.labels.slice(0,6):null,v:it.xl.series?(it.xl.series[0].values||it.xl.series[0].points.slice(0,3)).slice(0,6):null}));return {pick,kpi:rankColumns().measures.slice(0,3).map(c=>overall(computeMask(null),c,c.agg))}});
 fs.writeFileSync(path.join(__dirname,'pano_exp.json'),JSON.stringify(exp));
 const [dl]=await Promise.all([page.waitForEvent('download'),page.click('#exportPano')]);
 console.log('indirilen',dl.suggestedFilename());await dl.saveAs(path.join(__dirname,'pano_out.xlsx'));
 // Isı tablosu ve dağılım içeren tam pano
 await page.evaluate(()=>{STATE.filters={};STATE.specs.forEach(s=>s.hidden=false);renderAll()});await page.waitForTimeout(150);
 const [dl2]=await Promise.all([page.waitForEvent('download'),page.click('#exportPano')]);await dl2.saveAs(path.join(__dirname,'pano_full.xlsx'));
 console.log('HATALAR',errs,'AG',net);await b.close();
})().catch(e=>{console.error(e);process.exit(1)});
