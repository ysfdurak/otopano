const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch();for(const loc of ['tr-TR','en-US']){const page=await (await b.newContext({viewport:{width:390,height:844},locale:loc})).newPage();const errs=[];page.on('pageerror',e=>errs.push(e.message));
await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));await page.setInputFiles('#file',path.join(__dirname,'1_satis.csv'));await page.waitForSelector('#app:not([hidden])');
const r=[];for(const m of ['fx','match','tools','scen']){await page.evaluate(m=>setMode(m),m);await page.waitForTimeout(500);r.push(m+':'+(await page.evaluate(()=>document.documentElement.scrollWidth>innerWidth+1?'TAŞMA':'ok')))}
console.log(loc,r.join(' '),errs)}await b.close()})();
