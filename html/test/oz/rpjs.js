const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch();
for(const f of process.argv.slice(2)){const page=await b.newPage();await page.addInitScript(()=>{window.OTO_TEST_PANO=1});
 await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));await page.setInputFiles('#file',path.join(__dirname,f));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(300);
 console.log('=====',f);console.log(await page.evaluate(()=>{const ix=c=>c?STATE.columns.indexOf(c):-1;const o=[];
  DASHBOARDS.forEach(d=>{const m=pickM(d.words,d.m),dd=pickD(d.dims,d.dr);o.push(`D|${d.id}|${ix(m)}|${ix(dd)}|${ix(rpGoal(m))}`)});
  o.push(`AGE|${ix(rpAge())}|${ix(rpStatus(null))}`);return o.join('\n')}));await page.close()}
await b.close()})();
