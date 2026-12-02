const {chromium}=require('playwright');const path=require('path');const fs=require('fs');
const FXD=path.join(__dirname,'fx2'),SHOT=path.join(__dirname,'shots'),EXP=JSON.parse(fs.readFileSync(path.join(__dirname,'multi_exp.json')));
const OUT=path.join(__dirname,'out');fs.mkdirSync(OUT,{recursive:true});
(async()=>{
 const b=await chromium.launch();const ctx=await b.newContext({viewport:{width:1440,height:950},locale:'tr-TR',acceptDownloads:true});const page=await ctx.newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});
 const errs=[],net=[];const watch=(pg)=>{pg.on('pageerror',e=>errs.push(e.message));pg.on('console',m=>{if(m.type()==='error')errs.push(m.text())});pg.on('request',r=>{if(!/^(file|data|blob):/.test(r.url()))net.push(r.url())})};watch(page);
 await page.goto('file://'+path.join(__dirname,'..','dist','Otopano.html')+'#tumformuller');
 await page.setInputFiles('#file',path.join(FXD,'cok.xlsx'));await page.waitForSelector('#sheetPick:not([hidden])');
 console.log('secim',await page.locator('.pickrow').allInnerTexts().then(a=>a.map(x=>x.replace(/\s+/g,' '))));
 console.log('isaretli',await page.evaluate(()=>[...document.querySelectorAll('.pickrow input')].map(i=>[i.getAttribute('aria-label'),i.checked,i.disabled])));
 console.log('tablo henuz',await page.evaluate(()=>MODEL.tables.length));
 await page.screenshot({path:SHOT+'/pick.png'});
 await page.click('#sheetPick button:has-text("Devam et")');await page.waitForTimeout(500);
 const st=()=>page.evaluate(()=>{const t=STATE.byName.get('Tutar');let s=0;(t?t.values:[]).forEach(v=>{if(v)s+=v});return {tables:MODEL.tables.map(x=>x.sheet+':'+x.group+':'+x.on),N:STATE.N,sum:Math.round(s*100)/100,cols:STATE.names,panels:document.querySelectorAll('.panel').length}});
 console.log('ocak',JSON.stringify(await st()),EXP.ocak,EXP.sumO);
 await page.evaluate(()=>{STATE.ix.asked=true;ixSave();renderAll()});
 // Sonradan Subat ekle: birlesir
 await page.click('#rail button:has-text("Excel sayfalarını seç")');await page.waitForSelector('#sheetPick:not([hidden])');
 await page.check('.pickrow input[aria-label="cok.xlsx Subat"]');await page.waitForTimeout(80);
 console.log('etiket',await page.locator('.picktag').allInnerTexts());
 await page.click('#sheetPick button:has-text("Devam et")');await page.waitForTimeout(500);
 console.log('ocak+subat',JSON.stringify(await st()),EXP.ocak+EXP.subat,Math.round((EXP.sumO+EXP.sumS)*100)/100);
 // Ocagi cikar
 await page.click('#rail button:has-text("Excel sayfalarını seç")');await page.waitForSelector('#sheetPick:not([hidden])');
 await page.uncheck('.pickrow input[aria-label="cok.xlsx Ocak"]');await page.check('.pickrow input[aria-label="cok.xlsx Urunler"]');await page.click('#sheetPick button:has-text("Devam et")');await page.waitForTimeout(500);
 console.log('subat+urunler',JSON.stringify(await st()),await page.evaluate(()=>groupList()));
 // Birlestirme kapali
 await page.click('#rail button:has-text("Excel sayfalarını seç")');await page.waitForSelector('#sheetPick:not([hidden])');
 await page.check('.pickrow input[aria-label="cok.xlsx Ocak"]');await page.uncheck('.pickrow input[aria-label="cok.xlsx Urunler"]');await page.waitForTimeout(50);
 await page.uncheck('#sheetPick .toggle input');await page.waitForTimeout(50);await page.click('#sheetPick button:has-text("Devam et")');await page.waitForTimeout(500);
 console.log('birlesme yok',JSON.stringify(await st()),await page.evaluate(()=>groupList()));
 await page.click('#rail button:has-text("Excel sayfalarını seç")');await page.waitForSelector('#sheetPick:not([hidden])');
 await page.check('#sheetPick .toggle input');await page.waitForTimeout(50);await page.click('#sheetPick button:has-text("Devam et")');await page.waitForTimeout(500);
 console.log('yeniden birlesik',JSON.stringify(await st()),await page.evaluate(()=>groupList()));
 // Denetim ve renk
 await page.evaluate(()=>setMode('tools'));await page.waitForTimeout(200);
 const t=async n=>{await page.click(`.toolnav button:has-text("${n}")`);await page.waitForTimeout(150)};
 await t('Formül denetimi');console.log('denetim',(await page.locator('.toolbody > p.finding').innerText()),(await page.locator('.toolres tbody tr').allInnerTexts()).map(x=>x.replace(/\s+/g,' ')).slice(0,6));
 await page.click('#rail button:has-text("Excel sayfalarını seç")');await page.waitForSelector('#sheetPick:not([hidden])');await page.check('.pickrow input[aria-label="cok.xlsx Urunler"]');await page.click('#sheetPick button:has-text("Devam et")');await page.waitForTimeout(400);await page.evaluate(()=>setMode('tools'));await page.waitForTimeout(150);await t('Formül denetimi');console.log('denetim 2',await page.locator('.toolbody > p.finding').innerText());await page.click('#rail button:has-text("Excel sayfalarını seç")');await page.waitForSelector('#sheetPick:not([hidden])');await page.uncheck('.pickrow input[aria-label="cok.xlsx Urunler"]');await page.click('#sheetPick button:has-text("Devam et")');await page.waitForTimeout(400);await page.evaluate(()=>setMode('tools'));await page.waitForTimeout(150);
 await t('Renge göre');console.log('renk',(await page.locator('.toolbody tbody tr').allInnerTexts()).map(x=>x.replace(/\s+/g,' ')),EXP.yellow);
 // Etiket
 await t('QR ve barkod');await page.selectOption('.toolbody select >> nth=0','Kod');await page.waitForTimeout(60);await page.selectOption('.toolbody select >> nth=1','Şehir');await page.waitForTimeout(60);
 await page.click('.toolbody button:has-text("Etiketleri oluştur")');await page.waitForTimeout(250);
 console.log('qr',await page.locator('.toolres .finding').innerText(),await page.locator('.label').count());
 const fl=page.locator('.label').first();await fl.scrollIntoViewIfNeeded();await fl.locator('.qr').screenshot({path:OUT+'/qr.png'});
 console.log('qr metin',await fl.locator('.lt').innerText(),await page.evaluate(()=>getWS(MODEL.active).cols.find(c=>c.name==='Kod').values[0]));
 await page.screenshot({path:SHOT+'/labels.png'});
 await page.selectOption('.toolbody select >> nth=2','code128');await page.waitForTimeout(60);await page.click('.toolbody button:has-text("Etiketleri oluştur")');await page.waitForTimeout(250);
 const fl2=page.locator('.label').first();await fl2.locator('svg').screenshot({path:OUT+'/bar.png'});
 // Harita
 await page.click('#modes button[data-m="pano"]');await page.waitForTimeout(400);
 const parsed=await page.evaluate(()=>{const r=parseRequest('şehir haritası tutar');return r.spec});console.log('harita spec',JSON.stringify(parsed),await page.evaluate(()=>geoColumns().map(c=>c.name+':'+geoKind(c))));
 await page.fill('#askInput','şehir haritası tutar');await page.keyboard.press('Enter');await page.waitForTimeout(300);
 await page.click('#askBar button:has-text("Panoya ekle")');await page.waitForTimeout(400);
 const mp=page.locator('.trmap').first();await mp.scrollIntoViewIfNeeded();
 console.log('harita il',await mp.locator('path').count(),await page.evaluate(()=>{const s=STATE.specs.find(x=>x.type==='map');const b=buildChart(s,computeMask(null),'z');const C=STATE.byName.get('Şehir'),T=STATE.byName.get('Tutar'),o={};for(let i=0;i<STATE.N;i++){o[C.values[i]]=(o[C.values[i]]||0)+T.values[i]}return [b.finding,b.table.rows.slice(0,6),Object.entries(o).map(([k,v])=>[k,Math.round(v*100)/100]).sort((a,b)=>b[1]-a[1]).slice(0,3)]}));
 const box=await mp.boundingBox();await page.screenshot({path:SHOT+'/map.png'});
 const ist=await page.evaluate(()=>{const p=[...document.querySelectorAll('.trmap path')][TR_MAP.findIndex(x=>x.name==='Ankara')];const r=p.getBoundingClientRect();return {x:r.left+r.width/2,y:r.top+r.height/2}});
 await page.mouse.move(ist.x,ist.y);await page.waitForTimeout(120);console.log('harita ipucu',(await page.locator('#chartTip').innerText()).replace(/\n/g,' '));
 await page.mouse.click(ist.x,ist.y);await page.waitForTimeout(150);await page.click('#chartMenu button:has-text("Detaya git")');await page.waitForTimeout(200);console.log('harita detay',await page.locator('#drillPanel h2').innerText(),await page.evaluate(()=>DRILL.idx.length));await page.click('#drillPanel button:has-text("Panoya dön")');await page.waitForTimeout(150);
 // Bolge haritasi: Urunler
 // Yer imi, filtre, disa aktar
 const pre=await page.evaluate(()=>{const c=STATE.byName.get('Kanal');STATE.filters['Kanal']=new Set(['Web']);STATE.ix.slicers=['Kod'];ixSave();const l=bmList();l.push(captureBookmark('Web görünümü'));bmSave(l);renderAll();return {specs:STATE.specs.filter(s=>!s.hidden).length,tips:STATE.specs[0].ix||null}});
 const webN=await page.evaluate(()=>computeMask(null).reduce((a,b)=>a+b,0));console.log('filtreli',webN,JSON.stringify(pre));
 await page.click('#exportHtmlBtn');await page.waitForTimeout(150);await page.screenshot({path:SHOT+'/exportbar.png'});
 const save=async(n)=>{const [d]=await Promise.all([page.waitForEvent('download'),page.click('#exportBar button:has-text("Dosyayı oluştur")')]);const f=path.join(OUT,n);await d.saveAs(f);await page.waitForTimeout(100);return [f,d.suggestedFilename(),fs.statSync(f).size,await page.locator('#exportBar .fxnote').last().innerText()]};
 const v=await save('goruntu.html');console.log('goruntu',v.slice(1));
 await page.selectOption('#exportBar select >> nth=0','filtered');await page.waitForTimeout(100);
 console.log('uyari',await page.locator('#exportBar .fxnote').first().innerText());
 const fv=await save('filtreli.html');
 await page.selectOption('#exportBar select >> nth=0','all');await page.waitForTimeout(80);
 await page.selectOption('#exportBar select >> nth=-1','edit');await page.waitForTimeout(80);
 const ed=await save('duzen.html');
 // Yeni tarayici: goruntu
 const open=async(f,w,h)=>{const c2=await b.newContext({viewport:{width:w||1440,height:h||950},locale:'tr-TR',acceptDownloads:true,offline:true});const p=await c2.newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});watch(p);await p.goto('file://'+f+'#tumformuller');await p.waitForTimeout(700);return [c2,p]};
 const info=p=>p.evaluate(()=>{const t=STATE.byName.get('Tutar');const m=computeMask(null);let s=0,n=0;for(let i=0;i<STATE.N;i++)if(m[i]){n++;s+=t.values[i]||0}return {title:document.title,viewer:document.documentElement.classList.contains('viewer'),N:STATE.N,filt:Object.fromEntries(Object.entries(STATE.filters).map(([k,v])=>[k,[...v]])),rowsShown:n,sum:Math.round(s*100)/100,panels:document.querySelectorAll('.panel').length,bms:bmList().map(x=>x.name),slicers:document.querySelectorAll('.slicer').length,start:!document.getElementById('start').hidden,modes:getComputedStyle(document.getElementById('modes')).display,rail:getComputedStyle(document.getElementById('rail')).display}});
 const [c1,p1]=await open(v[0]);console.log('acilan goruntu',JSON.stringify(await info(p1)));await p1.screenshot({path:SHOT+'/viewer.png'});
 console.log(' goruntu dugmeler',await p1.locator('#topbar button:visible').allInnerTexts(),await p1.locator('.panel .tools .btn:visible').first().innerText());
 await p1.click('#bmBar .chip:has-text("Web")');await p1.waitForTimeout(250);
 await p1.evaluate(()=>{delete STATE.filters['Kanal'];renderAll()});await p1.waitForTimeout(250);console.log(' filtre kaldir',JSON.stringify((await info(p1)).rowsShown));
 await p1.click('.slicer .chip:has-text("A1")');await p1.waitForTimeout(250);console.log(' dilimleyici',(await info(p1)).rowsShown,await p1.evaluate(()=>{const c=STATE.byName.get('Kod');let n=0;c.values.forEach(v=>{if(v==='A1')n++});return n}));
 const mp1=await p1.evaluate(()=>{const p=[...document.querySelectorAll('.trmap path')][TR_MAP.findIndex(x=>x.name==='Ankara')];p.scrollIntoView();const r=p.getBoundingClientRect();return {x:r.left+r.width/2,y:r.top+r.height/2}});
 await p1.mouse.click(mp1.x,mp1.y);await p1.waitForTimeout(150);await p1.click('#chartMenu button:has-text("Detaya git")');await p1.waitForTimeout(200);console.log(' detay',await p1.locator('#drillPanel h2').innerText(),await p1.evaluate(()=>DRILL.idx.length));await p1.click('#drillPanel button:has-text("Panoya dön")');
 await c1.close();
 const [c3,p3]=await open(fv[0]);console.log('acilan filtreli',JSON.stringify(await info(p3)),await p3.evaluate(()=>[...new Set(STATE.byName.get('Kanal').values)]));await c3.close();
 const [c4,p4]=await open(ed[0]);console.log('acilan duzen',JSON.stringify(await info(p4)));
 await p4.evaluate(()=>setMode('fx'));await p4.waitForTimeout(200);console.log(' sekme fx',await p4.locator('#fxPanel h2').innerText());await p4.click('#modes button[data-m="pano"]');await p4.waitForTimeout(300);
 // Disa aktarilandan yeniden aktar
 await p4.click('#exportHtmlBtn');await p4.waitForTimeout(120);
 const [d4]=await Promise.all([p4.waitForEvent('download'),p4.click('#exportBar button:has-text("Dosyayı oluştur")')]);const f4=path.join(OUT,'ikinci.html');await d4.saveAs(f4);await c4.close();
 const [c5,p5]=await open(f4);console.log('ikinci kusak',JSON.stringify(await info(p5)));
 // Telefon
 await c5.close();const [c6,p6]=await open(v[0],390,800);console.log('mobil goruntu',await p6.evaluate(()=>[document.documentElement.scrollWidth,innerWidth]));await p6.screenshot({path:SHOT+'/m_viewer.png'});await c6.close();
 // Picker mobil
 const [c7,p7]=[await b.newContext({viewport:{width:390,height:800},locale:'tr-TR'}),null];const pg=await c7.newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});await pg.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));await pg.setInputFiles('#file',path.join(FXD,'cok.xlsx'));await pg.waitForSelector('#sheetPick:not([hidden])');console.log('mobil secim',await pg.evaluate(()=>[document.documentElement.scrollWidth,innerWidth]));await pg.screenshot({path:SHOT+'/m_pick.png'});
 // Vazgec
 await pg.click('#sheetPick button:has-text("Vazgeç")');console.log('vazgec',await pg.locator('#start').isVisible());
 console.log('HATALAR',errs,'AG',net);
 await b.close();
})().catch(e=>{console.error(e);process.exit(1)});
