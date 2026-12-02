const {chromium}=require('playwright');const path=require('path');const fs=require('fs');
const SHOT=path.join(__dirname,'shots');
(async()=>{
 const b=await chromium.launch();const page=await (await b.newContext({viewport:{width:1440,height:950},locale:'tr-TR',acceptDownloads:true})).newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});
 const errs=[],net=[];page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});page.on('request',r=>{if(!/^(file|data|blob):/.test(r.url()))net.push(r.url())});
 await page.goto('file://'+path.join(__dirname,'..','dist','Otopano.html')+'#tumformuller');
 await page.click('#sample');await page.waitForTimeout(450);
 const cases=['bölge bazında satış','bölgelere göre ciro','yıllar bazında satış','yıllara göre satış','yıllık satış','aylık satış','çeyreklik ciro','haftalık adet','aylık ortalama fiyat','kanallara göre aylık satış','bölge ve kanal satış','kategori bazında ortalama birim fiyat','marmarada kategoriye göre satış',"Ege'de kanal bazında ciro",'2024 yılında bölgelere göre satış','2023 aylık satış','son 6 ay satış','ilk 3 kategori satış','fiyat ile adet ilişkisi','fiyat dağılımı','bölgelere göre satış dağılımı','kanal payı','kategoriye göre kaç kayıt','toplam satış','marmara toplam ciro','bolgee bazinda satıs','kategorilere gore en yuksek fiyat','karadeniz bölgesi aylık satış','kediler uçar','bölge','trend','satış','aylık satış çubuk','yıllık satış çizgi'];
 const out=await page.evaluate(cs=>cs.map(t=>{const r=parseRequest(t);return [t,r.ok?(r.single?('TEK '+(r.single.y?r.single.y.name:'kayit')+'/'+r.single.agg+' '+JSON.stringify(r.where)):JSON.stringify(r.spec)):'YOK',(r.unknown||[]).join(',')]}),cases);
 out.forEach(o=>console.log(o[0],'=>',o[1],o[2]?('  ?? '+o[2]):''));
 // Yıllık toplam: bağımsız
 const yr=await page.evaluate(()=>{const s={type:'line',x:'Tarih',y:'Ciro (TL)',agg:'sum',grain:'year',asColumn:true};const b=buildChart(s,computeMask(null),'z');const C=STATE.byName.get('Ciro (TL)'),T=STATE.byName.get('Tarih');const m={};T.values.forEach((d,i)=>{const y=new Date(d).getUTCFullYear();m[y]=(m[y]||0)+(C.values[i]||0)});return {labels:b.xl.labels,vals:b.xl.series[0].values,exp:m,title:b.title,kind:b.xl.kind}});
 console.log('YIL',JSON.stringify(yr));
 const wh=await page.evaluate(()=>{const r=parseRequest('2024 yılında marmarada kanal bazında satış').spec;const b=buildChart(r,computeMask(null),'z');const C=STATE.byName.get('Ciro (TL)'),T=STATE.byName.get('Tarih'),B=STATE.byName.get('Bölge'),K=STATE.byName.get('Kanal');const m={};for(let i=0;i<STATE.N;i++){if(new Date(T.values[i]).getUTCFullYear()===2024&&B.values[i]==='Marmara'){m[K.values[i]]=(m[K.values[i]]||0)+(C.values[i]||0)}}return {title:b.title,l:b.xl.labels,v:b.xl.series[0].values,exp:m}});
 console.log('FILTRE',JSON.stringify(wh));
 const last=await page.evaluate(()=>{const r=parseRequest('son 6 ay satış');const b=buildChart(r.spec,computeMask(null),'z');return [b.title,b.xl.labels,r.spec]});console.log('SON',JSON.stringify(last));
 // UI
 await page.fill('#askInput','yıllar bazında satış');await page.click('button:has-text("Grafik getir")');await page.waitForTimeout(250);
 console.log('anladi',await page.locator('.askunderstood').innerText());
 await page.screenshot({path:SHOT+'/ask.png'});
 const n0=await page.locator('.panel').count();
 await page.click('#askBar button:has-text("Panoya ekle")');await page.waitForTimeout(250);
 console.log('eklendi',n0,'->',await page.locator('.panel').count(),await page.locator('.panel h3').first().innerText(),await page.locator('#askBar .fxnote').innerText());
 await page.fill('#askInput','marmara kanal payı');await page.keyboard.press('Enter');await page.waitForTimeout(200);
 console.log('anladi2',await page.locator('.askunderstood').innerText());
 await page.click('#askBar button:has-text("Filtreyi kaldır")');await page.waitForTimeout(150);console.log('filtre yok',await page.locator('.askunderstood').innerText());
 await page.click('#askBar button:has-text("Vazgeç")');
 await page.fill('#askInput','kediler uçar');await page.keyboard.press('Enter');await page.waitForTimeout(100);console.log('bos',await page.locator('#askBar .fxnote').innerText());
 // Liste
 await page.click('#askBar button:has-text("Tüm grafikler")');await page.waitForTimeout(350);console.log('sorgulu',await page.locator('.galhead h3').innerText());await page.click('.galhead button:has-text("Süzgeçleri temizle")');await page.waitForTimeout(250);
 console.log('liste',await page.locator('.galhead h3').innerText(),await page.locator('.galgroup').allInnerTexts(),await page.locator('.galrow').count(),await page.locator('.gald').count());
 await page.locator('.galrow').nth(2).getByRole('button',{name:'Önizle'}).click();await page.waitForTimeout(250);
 await page.screenshot({path:SHOT+'/gallery.png'});
 const n1=await page.locator('.panel').count();
 console.log('ilk',(await page.locator('.galt').allInnerTexts()).slice(0,8).join(' | '),await page.evaluate(()=>{const a=allCandidates();return [a.findIndex(x=>x.title==='Aylık toplam Adet, Kategori bazında'),a.filter(x=>x.title.includes('Aylık toplam Adet')).slice(0,3).map(x=>x.title)]}));await page.fill('#askInput','aylık toplam adet kategori');await page.waitForTimeout(250);await page.locator('.galrow',{hasText:'Aylık toplam Adet, Kategori'}).first().getByRole('button',{name:/ ekle$/}).click();await page.waitForTimeout(350);console.log('listeden',n1,'->',await page.locator('.panel').count());
 await page.fill('#askInput','adet');await page.waitForTimeout(250);console.log('arama',await page.locator('.galrow').count(),await page.evaluate(()=>document.activeElement.getAttribute('aria-label')));
 await page.click('#askBar button:has-text("Listeyi kapat")');
 // Excel: sütun görünümü
 const [dl]=await Promise.all([page.waitForEvent('download'),page.click('#exportPano')]);await dl.saveAs(path.join(__dirname,'ask_out.xlsx'));
 await page.reload();await page.click('#sample');await page.waitForTimeout(350);console.log('kalici',await page.evaluate(()=>STATE.specs.filter(s=>s.asColumn).map(s=>s.grain)));
 await page.evaluate(()=>{MODE;});await page.evaluate(()=>setMode('fx'));await page.waitForTimeout(100);console.log('sekme gizli',await page.locator('#askBar').isHidden());
 await page.setViewportSize({width:390,height:844});await page.click('#modes button[data-m=pano]');await page.waitForTimeout(300);console.log('mobil',await page.evaluate(()=>[document.documentElement.scrollWidth,innerWidth]));
 console.log('HATALAR',errs,'AG',net);await b.close();
})().catch(e=>{console.error(e);process.exit(1)});
