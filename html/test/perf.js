const {chromium}=require('playwright');const path=require('path');const fs=require('fs');
const D=path.join(__dirname,'perf'),SHOT=path.join(__dirname,'shots'),E=JSON.parse(fs.readFileSync(D+'/exp.json'));
const near=(a,b)=>{if(b===null||b===undefined)return a===null||a===undefined;if(a===null||a===undefined)return false;return Math.abs(a-b)<1e-6*Math.max(1,Math.abs(b))};
(async()=>{
 const b=await chromium.launch();const ctx=await b.newContext({viewport:{width:1440,height:950},locale:'tr-TR',acceptDownloads:true});const page=await ctx.newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});
 const errs=[],net=[];page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});page.on('request',r=>{if(!/^(file|data|blob):/.test(r.url()))net.push(r.url())});
 await page.goto('file://'+path.join(__dirname,'..','dist','Otopano.html')+'#tumformuller');
 await page.setInputFiles('#file',['maliyet','enflasyon','ciro','butce'].map(n=>path.join(D,n+'.xlsx')));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(400);
 await page.evaluate(()=>{STATE.ix.asked=true;MODEL.ixAsked=true;ixSave();renderAll()});
 await page.click('#modes button[data-m="perf"]');await page.waitForTimeout(300);
 console.log('tahmin',await page.evaluate(()=>{const c=PERF.cfg,l=g=>g?getWS(g).label:null;return Object.keys(SRC_DEFS).map(k=>[k,l(c[k].g),c[k].date,c[k].val,c[k].kind])}));
 await page.screenshot({path:SHOT+'/perf0.png'});
 // Ayarlar UI ile: Tur=Opex, kalem, ciro yil/ay, butce
 const cards=k=>page.locator('.perfsrc',{hasText:k}).first();
 await page.evaluate(()=>{const c=PERF.cfg,G=n=>groupsOn().find(g=>getWS(g).label.includes(n));
   Object.assign(c.actual,{g:G('maliyet'),date:'Tarih',val:'Tutar',dim:'Kalem',fCol:'Tür',fVals:['Opex']});
   Object.assign(c.inflation,{g:G('enflasyon'),date:'Tarih',val:'Endeks',kind:'index'});
   c.revenue={g:G('ciro'),date:null,year:'Yıl',month:'Ay',val:'Ciro',fCol:null,fVals:[],dim:null};
   c.budget={g:G('butce'),date:'Tarih',val:'Bütçe Opex',dim:'Kalem',fCol:null,fVals:[]};
   c.budgetRev={g:G('butce'),date:'Tarih',val:'Bütçe Ciro',fCol:null,fVals:[],dim:null};
   c.year=2025;perfSave();renderPerf()});
 await page.waitForTimeout(300);
 const run=(kind,val)=>page.evaluate(([kind,val])=>{const c=PERF.cfg;c.inflation.kind=kind;c.inflation.val=val;c.inflation.scale='pct';const r=perfCompute(c,'');return {warns:r.warns,month:perfRows(r,'month'),quarter:perfRows(r,'quarter'),year:perfRows(r,'year')[0],Y:r.Y}},[kind,val]);
 let bad=0,ok=0;
 const keysM=['py','f','pyi','a','rev','revPy','bc','br'],keysR=['count','py','pyi','a','g','gp','nom','rev','ratio','pyRatio','bc','br','bRatio','diff','sap','sapP'];
 for(const [k,v] of [['index','Endeks'],['yoy','Yillik'],['mom','Aylik']]){
   const r=await run(k,v);
   console.log(k,'uyari',r.warns);
   r.month.forEach((o,i)=>keysM.forEach(x=>{if(near(o[x],E[k].month[i][x]))ok++;else{bad++;if(bad<12)console.log('FARK ay',k,i+1,x,o[x],E[k].month[i][x])}}));
   [1,2,3,4].forEach((q,i)=>{const e=E[k].quarter[q];if(!e){if(!r.quarter[i].empty){bad++;console.log('bos ceyrek',q)}return}keysR.forEach(x=>{if(near(r.quarter[i][x],e[x]))ok++;else{bad++;if(bad<12)console.log('FARK c',k,q,x,r.quarter[i][x],e[x])}})});
   keysR.forEach(x=>{if(near(r.year[x],E[k].year[x]))ok++;else{bad++;if(bad<12)console.log('FARK y',k,x,r.year[x],E[k].year[x])}});
 }
 console.log('karsilastirma ok',ok,'fark',bad);
 const en=await page.evaluate(()=>{const c=PERF.cfg;c.inflation.kind='index';c.inflation.val='Endeks';const r=perfRoll('',perfCompute(c,'Enerji').months);return {a:r.a,py:r.py,pyi:r.pyi,g:r.g}});
 console.log('kalem',Object.keys(en).map(k=>near(en[k],E.enerji[k])),en);
 // Otomatik olcek: oran biciminde tablo
 const sc=await page.evaluate(()=>{const c=PERF.cfg;c.inflation.kind='fixed';c.inflation.fixed='50';const r=perfCompute(c,'');return [r.months[0].f,r.warns]});console.log('sabit',JSON.stringify(sc));
 await page.evaluate(()=>{const c=PERF.cfg;c.inflation.kind='index';c.inflation.val='Endeks';perfSave();PERF.open=false;renderPerf()});await page.waitForTimeout(300);
 await page.screenshot({path:SHOT+'/perf1.png',fullPage:true});
 console.log('uyari',await page.locator('#perfPanel > .fxnote').allInnerTexts());
 console.log('ozet',(await page.locator('#perfPanel .dsum').innerText()).replace(/\n/g,' | '));
 console.log('ay satir',await page.locator('#perfPanel .perft').first().locator('tbody tr').count());
 await page.click('.perfbar .chip:has-text("Çeyreklik")');await page.waitForTimeout(250);console.log('ceyrek',(await page.locator('#perfPanel .perft').first().locator('tbody tr').allInnerTexts()).map(x=>x.replace(/\s+/g,' ').slice(0,90)));
 await page.click('.perfbar .chip:has-text("Yıllık")');await page.waitForTimeout(250);await page.screenshot({path:SHOT+'/perf2.png',fullPage:true});
 await page.click('.perfbar .chip:has-text("Aylık")');await page.waitForTimeout(250);
 await page.selectOption('.perfbar select[aria-label="Kalem"]','Enerji');await page.waitForTimeout(250);console.log('kalem secili',(await page.locator('#perfPanel .dsum').innerText()).replace(/\n/g,' | ').slice(0,120));await page.selectOption('.perfbar select[aria-label="Kalem"]','');await page.waitForTimeout(250);
 const [d]=await Promise.all([page.waitForEvent('download'),page.click('#perfPanel button:has-text("Excel\'e aktar (formüllü)")')]);await d.saveAs(path.join(__dirname,'perf_out.xlsx'));console.log('indir',d.suggestedFilename());
 fs.writeFileSync(path.join(__dirname,'perf_exp.json'),JSON.stringify(await page.evaluate(()=>{const r=perfCompute(PERF.cfg,'');return {month:perfRows(r,'month'),quarter:perfRows(r,'quarter'),year:perfRows(r,'year')[0]}})));
 // Kalicilik: ayni dosyalar yeniden
 await page.reload();await page.setInputFiles('#file',['maliyet','enflasyon','ciro','butce'].map(n=>path.join(D,n+'.xlsx')));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(400);
 await page.click('#modes button[data-m="perf"]');await page.waitForTimeout(300);
 console.log('kayitli ayar',await page.evaluate(()=>{const c=PERF.cfg;return [c.actual.fCol,c.actual.fVals,c.revenue.month,c.budget.val,c.inflation.kind]}));
 // Disa aktar: goruntu + analiz
 await page.click('#modes button[data-m="pano"]');await page.waitForTimeout(250);
 await page.evaluate(()=>{MODEL.active=PERF.cfg.actual.g;activate()});await page.waitForTimeout(250);
 await page.click('#exportHtmlBtn');await page.waitForTimeout(120);
 const [d2]=await Promise.all([page.waitForEvent('download'),page.click('#exportBar button:has-text("Dosyayı oluştur")')]);const f=path.join(__dirname,'out','analiz.html');await d2.saveAs(f);
 const c2=await b.newContext({viewport:{width:1440,height:950},offline:true,locale:'tr-TR'});const p2=await c2.newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});p2.on('pageerror',e=>errs.push('E2:'+e.message));await p2.goto('file://'+f);await p2.waitForTimeout(600);
 console.log('goruntu sekmeler',await p2.locator('#modes button:visible').allInnerTexts());
 await p2.click('#modes button[data-m="perf"]');await p2.waitForTimeout(300);console.log('goruntu analiz',(await p2.locator('#perfPanel .dsum').innerText()).replace(/\n/g,' | ').slice(0,130),'ayar gorunur',await p2.locator('.perfcfg').isVisible());await c2.close();
 // Mobil
 await page.setViewportSize({width:390,height:800});await page.click('#modes button[data-m="perf"]');await page.waitForTimeout(350);console.log('mobil',await page.evaluate(()=>[document.documentElement.scrollWidth,innerWidth]));await page.screenshot({path:SHOT+'/m_perf.png'});
 console.log('HATALAR',errs,'AG',net);await b.close();
})().catch(e=>{console.error(e);process.exit(1)});
