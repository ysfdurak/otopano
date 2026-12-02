const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch();
 const files=process.argv.slice(2);
 for(const f of files){
  const ctx=await b.newContext({viewport:{width:1360,height:950},locale:'tr-TR',acceptDownloads:true});const page=await ctx.newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});const errs=[];
  page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});
  await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));
  await page.setInputFiles('#file',path.join(__dirname,f));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(300);
  await page.evaluate(()=>{try{STATE.ix.asked=true;MODEL.ixAsked=true;ixSave()}catch(e){}});
  await page.click('#modes button[data-m="ozet"]');await page.waitForTimeout(400);
  const [dl]=await Promise.all([page.waitForEvent('download'),page.click('.oz-xl')]);
  const out=path.join(__dirname,'out',f.replace(/\..*/,'')+'-ozet.xlsx');await dl.saveAs(out);
  console.log('OK',f,out,errs.length?'HATALAR '+errs.join(' | '):'');
  await ctx.close();
 }
 await b.close();})();
