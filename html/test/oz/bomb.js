const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch();const page=await b.newPage();const errs=[];page.on('pageerror',e=>errs.push(e.message));
 await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));
 const t=Date.now();await page.setInputFiles('#file',process.argv[2]);await page.waitForTimeout(6000);
 const msg=await page.evaluate(()=>document.body.innerText.match(/.*(sınır|bozuk|exceeds).*/)?.[0]);
 const mem=await page.evaluate(()=>performance.memory?Math.round(performance.memory.usedJSHeapSize/1e6):null);
 console.log({msg,ms:Date.now()-t,mem,errs});
 await page.setInputFiles('#file',path.join(__dirname,'3_stok.xlsx'));await page.waitForSelector('#app:not([hidden])',{timeout:15000});console.log('normal xlsx acildi');await b.close()})();
