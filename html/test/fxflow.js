const {chromium}=require('playwright');const path=require('path');const fs=require('fs');
const FX=path.join(__dirname,'fx2'),SHOT=path.join(__dirname,'shots');
(async()=>{
 const b=await chromium.launch();const page=await (await b.newContext({viewport:{width:1440,height:950},locale:'tr-TR',acceptDownloads:true})).newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});
 const errs=[],net=[];page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});
 page.on('request',r=>{if(!/^(file|data|blob):/.test(r.url()))net.push(r.url())});
 await page.goto('file://'+path.join(__dirname,'..','dist','Otopano.html')+'#tumformuller');
 await page.setInputFiles('#file',['satislar.xlsx','urunler.xlsx','sehirler.xlsx'].map(f=>path.join(FX,f)));
 await page.waitForFunction(()=>STATE.columns&&!document.getElementById('app').hidden);await page.waitForTimeout(250);
 console.log('gruplar',await page.evaluate(()=>[groupList(),MODEL.active,groupList().map(g=>getWS(g).label+':'+getWS(g).cols.map(c=>c.name+'/'+c.type).join(','))]));
 await page.evaluate(()=>setMode('fx'));await page.waitForTimeout(100);
 // Tüm formülleri programla ekle; aynı değerleri LibreOffice ile karşılaştıracağız
 const out=await page.evaluate(()=>{
  const w=getWS('A');const gU=groupList().find(g=>getWS(g).label==='urunler'),gS=groupList().find(g=>getWS(g).label==='sehirler');
  const specs=[
   {id:'lookup',p:{x:'Ürün Kodu',g:gU,lk:'Kod',ret:'Ad'}},
   {id:'lookup',p:{x:'Ürün Kodu',g:gU,lk:'Kod',ret:'Kategori',fb:'yok'}},
   {id:'lookup',p:{x:'Şehir',g:gS,lk:'Şehir',ret:'Bölge'}},
   {id:'sumifs',p:{g:'A',s:'Tutar',c1:'Şehir',m1:'col',a1:'Şehir'}},
   {id:'sumifs',p:{g:'A',s:'Tutar',c1:'Şehir',m1:'val',v1:'Ankara',more2:true,c2:'Adet',m2:'val',v2:'>4'}},
   {id:'countifs',p:{g:'A',c1:'Ürün Kodu',m1:'col',a1:'Ürün Kodu'}},
   {id:'countifs',p:{g:'A',c1:'Şehir',m1:'val',v1:'B*'}},
   {id:'averageifs',p:{g:'A',s:'Tutar',c1:'Ürün Kodu',m1:'col',a1:'Ürün Kodu'}},
   {id:'if',p:{x:'Tutar',op:'>',v:'1000',yes:'Yüksek',no:'Düşük',name:'Durum'}},
   {id:'if',p:{x:'Tutar',op:'>',v:'1000',link:'AND',x2:'Şehir',op2:'=',v2:'Ankara',yes:1,no:0,name:'İki'}},
   {id:'if',p:{x:'Not',op:'contains',v:'KALEM 2',yes:'var',no:'yok',name:'İçerir'}},
   {id:'trim',p:{x:'Not'}},{id:'concat',p:{x:'Şehir',y:'Ürün Kodu',sep:' - '}},{id:'upper',p:{x:'Ürün Kodu'}},{id:'lower',p:{x:'Ürün Kodu'}},{id:'proper',p:{x:'Not'}},
   {id:'left',p:{x:'Not',n:'4'}},{id:'right',p:{x:'Not',n:'3'}},{id:'mid',p:{x:'Not',s:'2',n:'3'}},{id:'len',p:{x:'Not'}},
   {id:'year',p:{x:'Tarih'}},{id:'month',p:{x:'Tarih'}},{id:'day',p:{x:'Tarih'}},{id:'today',p:{x:'Tarih'}},
   {id:'datedif',p:{x:'Tarih',y:'Bitiş',u:'d'}},{id:'datedif',p:{x:'Tarih',y:'Bitiş',u:'m'}},
   {id:'round',p:{x:'Tutar',n:'1'}},{id:'share',p:{x:'Tutar'}},{id:'change',p:{x:'Tutar',y:'Eski Tutar'}},{id:'rank',p:{x:'Tutar'}},{id:'running',p:{x:'Adet'}}
  ];
  specs.forEach(s=>addCalc(w,s));
  w.summary.push({col:'Tutar',fn:'SUM',label:'Toplam'},{col:'Adet',fn:'SUM',label:'Toplam'},{col:'Tutar',fn:'AVERAGE',label:'Ortalama'},{col:'Tutar',fn:'MAX',label:'En büyük'},{col:'Adet',fn:'MIN',label:'En küçük'},{col:'Ürün Kodu',fn:'COUNTA',label:'Dolu hücre'},{col:'Tutar',fn:'COUNT',label:'Sayı adedi'});
  const wrapCol=wsOf(w,'Ad');
  return {n:w.cols.length,sampleF:w.cols.filter(c=>c.spec).slice(0,4).map(c=>[c.name,c.build.formula(2),formulaTr(c.build.formula(2))]),errs:countErrs(wrapCol)};
 });
 console.log(JSON.stringify(out));
 await page.evaluate(()=>renderFx());
 await page.screenshot({path:SHOT+'/fx.png',fullPage:true});
 // JSON olarak beklenen değerler
 const exp=await page.evaluate(()=>{const w=getWS('A');return {head:w.cols.map(c=>c.name),rows:Array.from({length:w.N},(_,i)=>w.cols.map(c=>{const v=c.values[i];return isErr(v)?v.err:(c.type==='date'&&typeof v==='number'?v/864e5+25569:v)})),summary:w.summary.map(s=>[s.col,s.fn,(v=>isErr(v)?v.err:v)(summaryValue(w,wsOf(w,s.col),s.fn))])}});
 fs.writeFileSync(path.join(__dirname,'fx_expected.json'),JSON.stringify(exp));
 const [dl]=await Promise.all([page.waitForEvent('download'),page.click('#fxPanel button:has-text("Excel\'e aktar")')]);
 console.log('indirilen',dl.suggestedFilename());await dl.saveAs(path.join(__dirname,'fx_out.xlsx'));
 // UI: formül formu ile bir sütun ekle
 await page.evaluate(()=>{FXS.id='lookup';FXS.p={};renderFx()});
 await page.getByLabel('Formül',{exact:true}).selectOption('lookup');await page.waitForTimeout(80);
 const lab=(t)=>page.locator(`#fxPanel label.fxf:has(span:text-is("${t}")) select`);
 await lab('Aranacak değer').selectOption('Şehir');await page.waitForTimeout(60);
 const opts=await lab('Hangi listede').locator('option').allTextContents();console.log('liste secenek',opts);
 await lab('Hangi listede').selectOption({label:'sehirler'});await page.waitForTimeout(60);
 await lab('Listede eşleşen sütun').selectOption('Şehir');await page.waitForTimeout(60);
 await lab('Getirilecek sütun').selectOption('Bölge');await page.waitForTimeout(60);
 await page.screenshot({path:SHOT+'/fx2.png'});
 await page.click('button:has-text("Sütun olarak ekle")');await page.waitForTimeout(150);
 console.log('not',await page.locator('.fxnote').first().innerText());
 await page.click('button:has-text("Nedenini gör ve düzelt")');await page.waitForTimeout(200);
 console.log('eslesme',await page.locator('.mxsum').innerText());
 console.log('satirlar',await page.locator('table.mx tbody tr').allInnerTexts());
 await page.screenshot({path:SHOT+'/match.png',fullPage:true});
 const before=await page.evaluate(()=>countErrs(getWS('A').cols.at(-1)));
 await page.click('button:has-text("Kesin olan")');await page.waitForTimeout(200);
 console.log('sonuc',await page.locator('#matchPanel p.fxnote').first().innerText(),'hata',before,'->',await page.evaluate(()=>countErrs(getWS('A').cols.at(-1))));
 // Yazım hatasını onayla
 await page.evaluate(()=>document.querySelectorAll('details.mxdet').forEach(d=>{d.open=true}));await page.waitForTimeout(100);
 await page.locator('table.mx tbody tr',{hasText:'Ankra'}).locator('input[type=checkbox]').check();
 await page.click('button:has-text("İşaretlileri uygula")');await page.waitForTimeout(200);
 console.log('yazim',await page.locator('#matchPanel p.fxnote').first().innerText(),'Ankra kaldi',await page.evaluate(()=>wsOf(getWS('A'),'Şehir').values.filter(v=>v==='Ankra').length));
 await page.click('button:has-text("Son düzeltmeyi geri al")');await page.waitForTimeout(200);
 console.log('geri',await page.evaluate(()=>wsOf(getWS('A'),'Şehir').values.filter(v=>v==='Ankra').length));
 // Pano: formül sütunları görünür mü
 await page.click('#modes button[data-m=pano]');await page.waitForTimeout(400);
 console.log('pano',await page.evaluate(()=>[STATE.N,STATE.columns.length,STATE.columns.filter(c=>['Bölge','Durum','Ad'].includes(c.name)).map(c=>c.name+':'+c.type),document.querySelectorAll('.panel').length,!document.getElementById('kpis').hidden]));
 await page.screenshot({path:SHOT+'/pano_fx.png'});
 await page.setViewportSize({width:390,height:844});await page.evaluate(()=>setMode('fx'));await page.waitForTimeout(250);
 console.log('mobil',await page.evaluate(()=>[document.documentElement.scrollWidth,innerWidth]));await page.screenshot({path:SHOT+'/fx_m.png'});
 console.log('HATALAR',errs,'AG',net);await b.close();
})().catch(e=>{console.error(e);process.exit(1)});
