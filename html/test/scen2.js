const {chromium}=require('playwright');const path=require('path');
const FX=path.join(__dirname,'fx2');
(async()=>{
 const b=await chromium.launch();const page=await (await b.newContext({viewport:{width:1440,height:950},locale:'tr-TR'})).newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});
 const errs=[];page.on('pageerror',e=>errs.push(e.message));page.on('dialog',d=>d.accept());
 await page.goto('file://'+path.join(__dirname,'..','dist','Otopano.html')+'#tumformuller');
 await page.setInputFiles('#file',path.join(FX,'satislar.xlsx'));await page.waitForFunction(()=>STATE.columns&&!document.getElementById('app').hidden);await page.waitForTimeout(150);
 console.log('bagimlilik',await page.evaluate(()=>{const w=getWS('A');const a=addCalc(w,{id:'round',p:{x:'Tutar',n:'0'}},{name:'Yuv'});const c=addCalc(w,{id:'running',p:{x:'Yuv'}},{name:'Bir'});const m=moveCalc(w,c,-1);const ok=moveCalc(w,c,1);return [m,ok,w.cols.filter(x=>x.spec).map(x=>x.name),c.values[1]]}));
 console.log('duzen/ad',await page.evaluate(()=>{const w=getWS('A');const c=wsOf(w,'Yuv');renameCol(w,c,'Yuvarlak');recomputeAll();const r=wsOf(w,'Bir');return [r.spec.p.x,r.build.formula(2),r.values[1]]}));
 // eksik sütun eşleme: Adet kullanan senaryo, Miktar olan tablo
 await page.evaluate(()=>{const w=getWS('A');addCalc(w,{id:'running',p:{x:'Adet'}},{name:'Adet Bir'});scSave([{name:'T',steps:serializeSteps(w)}])});
 await page.click('#newFile');await page.setInputFiles('#file',path.join(FX,'yeni_ay.xlsx'));await page.waitForFunction(()=>STATE.columns&&!document.getElementById('app').hidden);await page.waitForTimeout(150);
 await page.evaluate(()=>setMode('scen'));await page.waitForTimeout(60);
 await page.click('button:has-text("Bu tabloda çalıştır")');await page.waitForTimeout(80);
 console.log('plan',await page.locator('.scplan tbody tr').allInnerTexts());
 console.log('buton',await page.locator('.scplan .fxactions button.main').innerText(),'eksik',await page.locator('.scplan label.fxf span').allInnerTexts());
 await page.locator('.scplan label.fxf:has(span:text-is("Adet")) select').selectOption('Miktar');await page.waitForTimeout(80);
 console.log('sonra',await page.locator('.scplan .fxactions button.main').innerText());
 await page.locator('.scplan .fxactions button.main').click();await page.waitForTimeout(150);
 console.log(await page.locator('#scenPanel .fxnote').first().innerText(),await page.evaluate(()=>{const w=getWS('A');const m=wsOf(w,'Miktar').values;let s=0;const c=wsOf(w,'Adet Bir');const e=m.map(v=>(s+=v));return [c.build.formula(3),c.values.every((v,i)=>v===e[i])]}));
 console.log('HATALAR',errs);await b.close();
})().catch(e=>{console.error(e);process.exit(1)});
