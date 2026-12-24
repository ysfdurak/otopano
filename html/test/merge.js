const {chromium}=require('playwright');const path=require('path');const fs=require('fs');
const FX=path.join(__dirname,'..','..','excel','test','fx'),SHOT=path.join(__dirname,'shots');
(async()=>{
 const b=await chromium.launch();const page=await (await b.newContext({viewport:{width:1440,height:900},locale:'tr-TR',acceptDownloads:true})).newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});
 const errs=[],net=[];page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});
 page.on('request',r=>{if(!/^(file|data|blob):/.test(r.url()))net.push(r.url())});
 await page.goto('file://'+path.join(__dirname,'..','dist','Otopano.html')+'#tumformuller');
 await page.setInputFiles('#file',['ocak.xlsx','subat.xlsx','personel.xlsx'].map(f=>path.join(FX,f)));await page.waitForFunction(()=>STATE.columns&&!document.getElementById('app').hidden);await page.waitForTimeout(300);
 const q=()=>page.evaluate(()=>{const m=computeMask();const C=STATE.byName.get('Ciro');const B=STATE.byName.get('Bölge');return {file:STATE.fileName,N:STATE.N,rows:m.reduce((a,b)=>a+b,0),totals:STATE.totals,dupes:STATE.dupes,sum:C?+overall(m,C,'sum').toFixed(2):null,bolge:B?Object.fromEntries([...groupBy(m,B.values,null,'count')].map(([k,a])=>[k,a.rows])):null,groups:groupList(),cols:STATE.columns.map(c=>c.name+':'+c.type),panels:[...document.querySelectorAll('.panel h3')].length,notes:STATE.notes.map(n=>n.k+' '+n.t).slice(0,4)}});
 console.log('birlesik',JSON.stringify(await q()));
 await page.screenshot({path:SHOT+'/merged.png',fullPage:true});
 // Marmara filtresi: eklentideki sonuçla aynı olmalı (58 satır, 38448,42)
 await page.evaluate(()=>{STATE.filters={'Bölge':new Set(['Marmara'])};renderAll()});
 console.log('Marmara',JSON.stringify((({rows,sum})=>({rows,sum}))(await q())));
 await page.click('text=Filtreleri temizle');
 // Kaynak filtresi
 await page.click('summary:has-text("Kaynak Dosya")');await page.locator('details.f[open] label:has-text("ocak.xlsx")').click();await page.waitForTimeout(150);
 console.log('sadece ocak',JSON.stringify((({rows,sum})=>({rows,sum}))(await q())));await page.keyboard.press('Escape');await page.click('text=Filtreleri temizle');
 // Tablo kapat
 await page.getByLabel('subat.xlsx / Satis dahil').uncheck();await page.waitForTimeout(250);
 const a=await q();console.log('subat kapali',a.file,a.N,a.sum,a.cols.join());
 await page.getByLabel('subat.xlsx / Satis dahil').check();await page.waitForTimeout(250);
 // Pano değiştir
 await page.getByLabel('Gösterilen pano').selectOption('B');await page.waitForTimeout(250);
 const p=await q();console.log('pano B',p.file,p.N,p.cols.join());
 await page.getByLabel('Gösterilen pano').selectOption('A');await page.waitForTimeout(250);
 // Elle gruplama: personel A'ya
 await page.getByLabel('personel.xlsx / Personel grubu').selectOption('A');await page.waitForTimeout(250);
 const g=await q();console.log('elle grup',g.N,g.sum,g.groups,g.notes.slice(0,2));
 await page.getByLabel('personel.xlsx / Personel grubu').selectOption('B');await page.waitForTimeout(250);
 // Dosyalar arası tekrar + ekleme + aynı ad yenileme
 const dir=fs.mkdtempSync(path.join(__dirname,'tmp'));
 fs.writeFileSync(dir+'/x1.csv','Tarih;Bölge;Tutar\n01.01.2024;Ege;1.234,50\n02.01.2024;EGE;10,00\n');
 fs.writeFileSync(dir+'/x2.csv','bölge;TUTAR;tarih\nEge;1.234,50;01.01.2024\nMarmara;1,000.25;03.01.2024\n');
 await page.click('#newFile');await page.setInputFiles('#file',dir+'/x1.csv');await page.waitForTimeout(300);
 console.log('tek',JSON.stringify(await page.evaluate(()=>[STATE.fileName,STATE.N,STATE.columns.map(c=>c.name)])));
 await page.click('#addFile').catch(()=>{});
 await page.evaluate(()=>{appendNext=true});await page.setInputFiles('#file',dir+'/x2.csv');await page.waitForTimeout(400);
 const r=()=>page.evaluate(()=>{const T=STATE.byName.get('Tutar');return {N:STATE.N,dupes:STATE.dupes,sum:overall(computeMask(),T,'sum'),uniqB:STATE.byName.get('Bölge').uniq,tables:MODEL.tables.length}});
 console.log('eklendi',JSON.stringify(await r()));
 await page.evaluate(()=>setMode('check'));await page.getByLabel(/Yinelenen/).check();await page.waitForTimeout(200);console.log('tekrar cikti',JSON.stringify(await r()));
 await page.setViewportSize({width:390,height:844});await page.waitForTimeout(300);console.log('mobil',await page.evaluate(()=>[document.documentElement.scrollWidth,innerWidth]));
 fs.rmSync(dir,{recursive:true});
 console.log('HATALAR',errs,'AG',net);await b.close();
})().catch(e=>{console.error(e);process.exit(1)});
