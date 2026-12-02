const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch();const ctx=await b.newContext({viewport:{width:1350,height:860},locale:'tr-TR',acceptDownloads:true});const page=await ctx.newPage();
 const errs=[];page.on('pageerror',e=>errs.push('PE '+e.message));page.on('console',m=>{if(m.type()==='error'||/Content Security/i.test(m.text()))errs.push(m.text().slice(0,200))});
 await page.addInitScript(()=>{document.addEventListener('securitypolicyviolation',e=>console.error('CSPV '+e.violatedDirective+' '+e.blockedURI))});
 await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));
 for(const f of ['1_satis.csv','3_stok.xlsx']){
  await page.setInputFiles('#file',path.join(__dirname,f));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(800);
  for(const m of ['pano','ozet','rep','perf','fx','match','tools','scen']){await page.evaluate(m=>setMode(m),m);await page.waitForTimeout(400)}
  await page.evaluate(()=>setMode('ozet'));
  const [d]=await Promise.all([page.waitForEvent('download'),page.click('#ozetPanel button:has-text("Excel\'e aktar")')]);
  await page.evaluate(()=>setMode('pano'));await page.waitForTimeout(300);
  await page.evaluate(()=>{const b=document.querySelector('#newFile');b&&b.click()});await page.waitForTimeout(300);
 }
 // PNG indir, tema
 console.log('ihlal/hata',errs);await b.close()})();
