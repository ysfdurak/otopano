const {chromium}=require('playwright');const path=require('path');const fs=require('fs');
const FX=path.join(__dirname,'fx2'),SHOT=path.join(__dirname,'shots');
(async()=>{
 const b=await chromium.launch();const ctx=await b.newContext({viewport:{width:1440,height:950},locale:'tr-TR',acceptDownloads:true});const page=await ctx.newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});
 const errs=[];page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});
 page.on('dialog',d=>d.accept());
 const url='file://'+path.join(__dirname,'..','dist','Otopano.html');
 await page.goto(url+'#tumformuller');
 await page.setInputFiles('#file',['satislar.xlsx','urunler.xlsx','sehirler.xlsx'].map(f=>path.join(FX,f)));
 await page.waitForFunction(()=>STATE.columns&&!document.getElementById('app').hidden);await page.waitForTimeout(200);
 await page.evaluate(()=>setMode('fx'));await page.waitForTimeout(80);
 const lab=(t)=>page.locator(`#fxPanel label.fxf:has(span:text-is("${t}")) select`);
 const txt=(t)=>page.locator(`#fxPanel label.fxf:has(span:text-is("${t}")) input`);
 const form=async(id)=>{await page.locator('#fxPanel select[aria-label="Formül"]').selectOption(id);await page.waitForTimeout(40)};
 const add=async()=>{await page.locator('#fxPanel .fxactions button.main').first().click();await page.waitForTimeout(60)};
 // 1 DÜŞEYARA, sağa
 await form('lookup');await lab('Aranacak değer').selectOption('Ürün Kodu');await lab('Hangi listede').selectOption({label:'urunler'});await lab('Listede eşleşen sütun').selectOption('Kod');await lab('Getirilecek sütun').selectOption('Ad');await add();
 // 2 EĞER, önceki adımın sonucunu kullanır
 await form('if');await lab('Bakılacak sütun').selectOption('Tutar');await txt('Değer').fill('1000');await txt('Değer').press('Tab');await txt('Yeni sütunun adı').fill('Durum');await txt('Yeni sütunun adı').press('Tab');await add();
 // 3 Birden çok sütuna YUVARLA, ayrı sayfaya
 await form('round');await lab('Sütun').selectOption('Tutar');await txt('Virgülden sonra basamak').fill('0');await txt('Virgülden sonra basamak').press('Tab');
 await lab('Nereye yazılsın').selectOption('sheet');await page.waitForTimeout(40);
 await page.locator('#fxPanel details.fxalso summary').click();await page.locator('#fxPanel details.fxalso label:has-text("Eski Tutar") input').check();await page.waitForTimeout(40);
 await page.screenshot({path:SHOT+'/sc_form.png'});
 await add();
 // 4 Ayrı sayfada, sağdaki ve ayrı sayfadaki sütunu kullanan formül
 await form('concat');await lab('Birinci sütun').selectOption('Ad');await lab('İkinci sütun').selectOption('Tutar (yuvarlanmış)');await add();
 // 5 ETOPLA ayrı sayfaya
 await form('sumifs');await lab('Hangi listede hesaplansın').selectOption({index:0});await lab('Hesaplanacak sayı sütunu').selectOption('Tutar');await lab('1. koşulun sütunu').selectOption('Şehir');await lab('Bu tablodaki sütun').selectOption('Şehir');await add();
 // 6 Toplam
 await lab('Nereye yazılsın').selectOption('right').catch(()=>{});
 await form('sum');await lab('Sütun').selectOption('Tutar');await add();
 // 7 DÜŞEYARA şehir; eşleşme
 await form('lookup');await lab('Nereye yazılsın').selectOption('right');await lab('Aranacak değer').selectOption('Şehir');await lab('Hangi listede').selectOption({label:'sehirler'});await lab('Listede eşleşen sütun').selectOption('Şehir');await lab('Getirilecek sütun').selectOption('Bölge');await add();
 await page.click('button:has-text("Nedenini gör ve düzelt")');await page.waitForTimeout(120);
 await page.click('button:has-text("Kesin olan")');await page.waitForTimeout(120);
 await page.evaluate(()=>document.querySelectorAll('details.mxdet').forEach(d=>{d.open=true}));await page.waitForTimeout(100);
 await page.locator('table.mx tbody tr',{hasText:'Ankra'}).locator('input[type=checkbox]').check();
 await page.click('button:has-text("İşaretlileri uygula")');await page.waitForTimeout(150);
 console.log('sira',await page.evaluate(()=>getWS('A').cols.filter(c=>c.spec).map(c=>c.name+(c.out?'@'+c.out:''))));
 // Sıralama: bağımlı formül önüne geçemez
 await page.evaluate(()=>setMode('fx'));await page.waitForTimeout(80);
 await page.locator('.fxrow',{hasText:'Ad + Tutar'}).getByRole('button',{name:/yukarı/}).click();await page.waitForTimeout(60);
 console.log('engel',await page.locator('.fxnote').first().innerText());
 await page.screenshot({path:SHOT+'/sc_list.png',fullPage:true});
 // Excel ve bağımsız hesap
 const dump=()=>page.evaluate(()=>{const out={};groupsOn().forEach(g=>{const w=getWS(g);w.cols.filter(c=>c.spec).forEach(c=>{const s=colSheet(w,c);(out[s]=out[s]||[]).push({col:idxOf(w,c),name:c.name,formula:(CURS=s,c.build.formula(2)),values:c.values.map(v=>isErr(v)?v.err:v)})})});return out});
 fs.writeFileSync(path.join(__dirname,'sc1.json'),JSON.stringify(await dump()));
 let [dl]=await Promise.all([page.waitForEvent('download'),page.click('#fxPanel button:has-text("Excel\'e aktar")')]);await dl.saveAs(path.join(__dirname,'sc1.xlsx'));
 // Senaryo kaydet
 await page.click('.fxadded button:has-text("Senaryo olarak kaydet")');await page.waitForTimeout(100);
 console.log('adimlar',await page.locator('.scsteps li').allInnerTexts());
 await page.locator('input[aria-label="Senaryo adı"]').fill('Aylık rapor');await page.click('button:has-text("Senaryoyu kaydet")');await page.waitForTimeout(80);
 [dl]=await Promise.all([page.waitForEvent('download'),page.click('button:has-text("Dosyaya indir")')]);console.log('json',dl.suggestedFilename());const jf=path.join(__dirname,'aylik.otopano.json');await dl.saveAs(jf);
 // Yeni oturum: dosya içe aktar, yeni ay
 await page.reload();
 await page.setInputFiles('#file',['yeni_ay.xlsx','urunler.xlsx','sehirler.xlsx'].map(f=>path.join(FX,f)));
 await page.waitForFunction(()=>STATE.columns&&!document.getElementById('app').hidden);await page.waitForTimeout(200);
 await page.evaluate(()=>setMode('scen'));await page.waitForTimeout(80);
 console.log('kalici',await page.locator('.scrow b').allInnerTexts());
 await page.evaluate(()=>{scSave([])});await page.evaluate(()=>renderScen());
 await page.locator('#scenPanel input[type=file]').setInputFiles(jf);await page.waitForTimeout(150);
 console.log('ice',await page.locator('.fxnote').first().innerText());
 await page.click('button:has-text("Bu tabloda çalıştır")');await page.waitForTimeout(100);
 console.log('plan',await page.locator('.scplan tbody tr').allInnerTexts());
 console.log('eksik',await page.locator('.scplan label.fxf span').allInnerTexts());
 await page.screenshot({path:SHOT+'/sc_plan.png',fullPage:true});
 await page.locator('.scplan label.fxf:has(span:text-is("Adet")) select').selectOption('Miktar').catch(()=>{});await page.waitForTimeout(80);
 await page.locator('.scplan .fxactions button.main').click();await page.waitForTimeout(250);
 console.log('sonuc',await page.locator('#scenPanel .fxnote').first().innerText());
 console.log('yeni',await page.evaluate(()=>{const w=getWS('A');return {cols:w.cols.filter(c=>c.spec).map(c=>c.name+(c.out?'@'+c.out:'')),ankra:wsOf(w,'şehir').values.filter(v=>v==='Ankra').length,izmir:wsOf(w,'şehir').values.filter(v=>v==='Izmir').length,hata:w.cols.filter(c=>c.spec).map(c=>countErrs(c)),sum:w.summary.map(z=>z.col+':'+summaryValue(w,wsOf(w,z.col),z.fn))}}));
 fs.writeFileSync(path.join(__dirname,'sc2.json'),JSON.stringify(await dump()));
 [dl]=await Promise.all([page.waitForEvent('download'),page.click('#scenPanel button:has-text("Excel\'e aktar")')]);await dl.saveAs(path.join(__dirname,'sc2.xlsx'));
 // Eksik liste: yalnız yeni_ay
 await page.reload();await page.setInputFiles('#file',path.join(FX,'yeni_ay.xlsx'));await page.waitForFunction(()=>STATE.columns&&!document.getElementById('app').hidden);await page.waitForTimeout(150);
 await page.evaluate(()=>setMode('scen'));await page.waitForTimeout(60);
 await page.evaluate(()=>{const s=scList();SC.plan=s[0];SC.map={};renderScen()});await page.waitForTimeout(80);
 console.log('liste yok',(await page.locator('.scplan tbody tr').allInnerTexts()).slice(0,2),await page.locator('.scplan .fxactions button.main').innerText());
 // Bozuk json
 fs.writeFileSync(path.join(__dirname,'bozuk.json'),'{"name":"x"}');
 await page.locator('#scenPanel input[type=file]').setInputFiles(path.join(__dirname,'bozuk.json'));await page.waitForTimeout(100);
 console.log('bozuk',await page.locator('.fxnote').first().innerText());
 await page.setViewportSize({width:390,height:844});await page.waitForTimeout(150);console.log('mobil',await page.evaluate(()=>[document.documentElement.scrollWidth,innerWidth]));
 console.log('HATALAR',errs);await b.close();
})().catch(e=>{console.error(e);process.exit(1)});
