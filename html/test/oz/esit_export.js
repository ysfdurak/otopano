/* Eşitlik testi için: verilen dosyaların Özet'ini tarayıcıdan Excel'e aktarır (tr-TR) */
const {chromium}=require('playwright');const path=require('path');
const OUT=process.argv[2];const FILES=process.argv.slice(3);
(async()=>{const b=await chromium.launch();const ctx=await b.newContext({locale:'tr-TR',acceptDownloads:true});const page=await ctx.newPage();
await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));
for(const f of FILES){await page.setInputFiles('#file',path.join(__dirname,f));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(600);
  await page.evaluate(()=>setMode('ozet'));await page.waitForTimeout(300);
  const dl=page.waitForEvent('download');await page.click('.oz-xl');const d=await dl;await d.saveAs(path.join(OUT,f.replace(/\.\w+$/,'')+'.xlsx'))}
await b.close()})();
