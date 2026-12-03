const {chromium}=require('playwright');const path=require('path');const fs=require('fs');
const FX=path.join(__dirname,'fixtures'),SHOT=path.join(__dirname,'shots');
const raw=(name,agg)=>{};
(async()=>{
 const b=await chromium.launch();const ctx=await b.newContext({viewport:{width:1440,height:900},locale:'tr-TR',acceptDownloads:true});
 const page=await ctx.newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});const errs=[];
 page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});
 const url='file://'+path.join(__dirname,'..','dist','Otopano.html');
 await page.goto(url+'#tumformuller');
 // Türkçe dosya adı: gerçek File nesnesiyle
 await page.evaluate(()=>handleFile(new File(['Şehir;Tutar\nİzmir;5\nBursa;7\nİzmir;8\n'],'dağınık şehir.csv')));await page.waitForTimeout(200);
 console.log('tr file',await page.evaluate(()=>[STATE.fileName,STATE.N,overall(computeMask(),STATE.byName.get('Tutar'),'sum')]));
 await page.click('#newFile');
 await page.setInputFiles('#file',path.join(FX,'tr_dagnik.csv'));await page.waitForTimeout(400);
 const q=()=>page.evaluate(()=>{const m=computeMask();const T=STATE.byName.get('Tutar'),S=STATE.byName.get('Şehir');
  return {sum:+overall(m,T,'sum').toFixed(2),rows:m.reduce((a,b)=>a+b,0),city:Object.fromEntries([...groupBy(m,S.values,T,'sum')].map(([k,a])=>[k,+a.sum.toFixed(2)])),kpi:document.querySelector('.kpi').innerText.replace(/\n/g,' | '),oran:STATE.byName.get('Oran').type+'/'+STATE.byName.get('Oran').agg+'/'+STATE.byName.get('Oran').unit+'/'+overall(m,STATE.byName.get('Oran'),'mean')}});
 console.log('base',await q());
 // çoğaltılanları çıkar
 // düzeltme kutuları Veriyi düzelt > Veri kontrolü'nde
 await page.evaluate(()=>setMode('check'));await page.getByLabel(/Yinelenen/).check();await page.evaluate(()=>setMode('pano'));await page.waitForTimeout(150);console.log('dedupe',(await q()).rows);
 await page.evaluate(()=>setMode('check'));await page.getByLabel(/Yinelenen/).uncheck();await page.evaluate(()=>setMode('pano'));await page.waitForTimeout(150);
 // çubuk tıklama: Bursa
 const box=await page.evaluate(()=>{const c=[...charts.values()].find(c=>c.config.type==='bar'&&c.options.indexAxis==='y');const i=c.data.labels.indexOf('Bursa');const el=c.getDatasetMeta(0).data[i];const r=c.canvas.getBoundingClientRect();c.canvas.scrollIntoView();const r2=c.canvas.getBoundingClientRect();return {x:r2.left+el.base+(el.x-el.base)/2,y:r2.top+el.y}});
 await page.mouse.click(box.x,box.y);await page.waitForTimeout(200);
 console.log('click Bursa',await page.evaluate(()=>Object.entries(STATE.filters).map(([k,s])=>[k,[...s]])));
 await page.screenshot({path:SHOT+'/filtered.png',fullPage:true});
 // Kategori filtresi A
 await page.click('summary:has-text("Ürün Grubu")');await page.locator('details.f[open] label:has-text("A (")').click();await page.waitForTimeout(200);
 console.log('Bursa+A',(await q()).sum,'popup stays',await page.locator('details.f[open]').count());
 await page.keyboard.press('Escape');
 await page.click('text=Filtreleri temizle');
 // Tarih preset
 await page.click('summary:has-text("Tüm tarihler")');await page.click('.preset:has-text("Son 30 gün")');await page.waitForTimeout(200);console.log('30gün',(await q()).rows);
 await page.click('text=Filtreleri temizle');await page.waitForTimeout(100);
 // Düzenle: ilk paneli sırayla her türe çevir
 await page.locator('.panel').first().locator('button:has-text("Düzenle")').click();
 for(const t of ['Çubuk','Pay','Isı tablosu','Histogram','Çizgi (zaman)']){
  await page.locator('.panel').first().locator('.edit select').first().selectOption({label:t});await page.waitForTimeout(120);
  console.log(' tür',t,await page.locator('.panel').first().locator('h3').innerText());
 }
 await page.locator('.panel').first().locator('.edit label:has(span:text-is("Kırılım")) select').selectOption('Ürün Grubu');await page.waitForTimeout(120);
 await page.locator('.panel').first().locator('.edit label:has(span:text-is("Zaman")) select').selectOption('quarter');await page.waitForTimeout(120);
 console.log(' sonuç',await page.locator('.panel').first().locator('h3').innerText());
 await page.screenshot({path:SHOT+'/edit.png'});
 // Tablo görünümü
 await page.locator('.panel').first().locator('button:has-text("Tablo")').click();await page.waitForTimeout(100);
 console.log('tablo satır',await page.locator('.panel').first().locator('tbody tr').count());
 await page.locator('.panel').first().locator('button:has-text("Grafik")').click();
 // Sütun tipi değiştir: Oran -> kategori
 await page.evaluate(()=>{const d=document.querySelector('#rail details.railcols');if(d)d.open=true});await page.getByLabel('Müşteri No tipi').selectOption('category');await page.waitForTimeout(250);
 await page.getByLabel('Müşteri No tipi').selectOption('id');await page.waitForTimeout(250);
 // Kaydedilen düzen: yeniden yükle, aynı dosya
 const n=await page.locator('.panel').count();
 await page.reload();await page.setInputFiles('#file',path.join(FX,'tr_dagnik.csv'));await page.waitForTimeout(400);
 console.log('düzen geri geldi',n,await page.locator('.panel').count(),await page.locator('.panel').first().locator('h3').innerText(),'reset görünür',await page.locator('#resetLayout').isVisible());
 await page.click('#resetLayout');await page.waitForTimeout(200);console.log('oto',await page.locator('.panel').first().locator('h3').innerText());
 // CSV dışa aktarma
 const [dl]=await Promise.all([page.waitForEvent('download'),page.click('#exportCsv')]);const fp=path.join(__dirname,'export.csv');await dl.saveAs(fp);
 console.log(dl.suggestedFilename(),fs.readFileSync(fp,'utf8').split('\r\n').slice(0,3));
 // PNG
 const [dp]=await Promise.all([page.waitForEvent('download'),page.locator('button:has-text("PNG")').first().click()]);console.log(dp.suggestedFilename());
 // Excel sayfa değiştir
 await page.click('#newFile');await page.setInputFiles('#file',path.join(FX,'rapor.xlsx'));await page.waitForSelector('#sheetPick:not([hidden])');await page.click('#sheetPick button:has-text("Tümünü seç")');await page.click('#sheetPick button:has-text("Devam et")');await page.waitForTimeout(400);
 console.log('xlsx',await page.evaluate(()=>[groupList(),STATE.N,overall(computeMask(),STATE.byName.get('Gelir'),'sum'),overall(computeMask(),STATE.byName.get('Adet'),'sum'),fmtDate(STATE.byName.get('Tarih').min),fmtDate(STATE.byName.get('Tarih').max)]));
 await page.getByLabel('Gösterilen pano').selectOption('B');await page.waitForTimeout(300);
 console.log('Personel',await page.evaluate(()=>STATE.columns.map(c=>c.name+':'+c.type+':'+c.agg)),await page.locator('.panel h3').allInnerTexts());
 // Koyu tema, mobil, yazdır
 await page.click('#newFile');await page.click('#sample');await page.waitForTimeout(300);
 await page.click('#themeBtn');await page.waitForTimeout(300);await page.screenshot({path:SHOT+'/dark.png',fullPage:true});
 await page.emulateMedia({media:'print'});await page.evaluate(()=>window.dispatchEvent(new Event('beforeprint')));await page.waitForTimeout(300);
 await page.pdf({path:path.join(SHOT,'print.pdf'),format:'A4',landscape:true,printBackground:true});
 await page.emulateMedia({media:'screen'});await page.evaluate(()=>window.dispatchEvent(new Event('afterprint')));await page.waitForTimeout(200);
 await page.click('#themeBtn');
 await page.setViewportSize({width:390,height:844});await page.waitForTimeout(400);
 console.log('mobil taşma',await page.evaluate(()=>[document.documentElement.scrollWidth,innerWidth]));
 await page.screenshot({path:SHOT+'/mobile.png'});
 await page.setViewportSize({width:1440,height:900});
 // Büyük dosya
 const big=['Tarih;Bölge;Ürün;Tutar;Adet'];for(let i=0;i<200000;i++){const d=new Date(Date.UTC(2021,0,1+i%1400)).toISOString().slice(0,10);big.push(`${d};B${i%7};U${i%40};${(i%977)+0.5};${i%9+1}`)}
 fs.writeFileSync(path.join(__dirname,'big.csv'),big.join('\n'));
 await page.click('#newFile');const t0=Date.now();await page.setInputFiles('#file',path.join(__dirname,'big.csv'));await page.waitForFunction(()=>STATE.N===200000&&document.querySelectorAll('.panel').length>0,null,{timeout:60000});
 console.log('200k yükleme ms',Date.now()-t0);
 const t1=await page.evaluate(()=>{const t=performance.now();STATE.filters={Bölge:new Set(['B1'])};renderAll();return performance.now()-t});console.log('filtre ms',Math.round(t1));
 console.log('HATALAR',errs);await b.close();
})().catch(e=>{console.error(e);process.exit(1)});
