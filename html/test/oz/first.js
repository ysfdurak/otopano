const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch();
for(const loc of ['tr-TR','en-US']){const page=await (await b.newContext({viewport:{width:390,height:844},locale:loc})).newPage();const errs=[];page.on('pageerror',e=>errs.push(e.message));
 await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));
 await page.setInputFiles('#file',path.join(__dirname,'1_satis.csv'));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(800);
 const r=await page.evaluate(()=>({mode:MODE,tabs:[...document.querySelectorAll('#modes button')].map(b=>{const x=b.getBoundingClientRect();return b.innerText+(x.right<=innerWidth?'':'(dışarıda)')}),sub:document.querySelector('#submodes').hidden}));
 await page.click('#modes button[data-m=arac]');await page.waitForTimeout(300);
 const r2=await page.evaluate(()=>({mode:MODE,sub:[...document.querySelectorAll('#submodes [role=tab]')].map(b=>b.innerText)}));
 await page.evaluate(()=>setMode('pano'));await page.waitForTimeout(300);
 const k=await page.locator('#kpis').innerText();
 console.log(loc,JSON.stringify(r),JSON.stringify(r2),k.split('\n').slice(0,6).join(' | '),errs);await page.screenshot({path:path.join(__dirname,'ux','first_'+loc+'.png')});}
await b.close()})();
