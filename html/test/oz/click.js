const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch();
 for(const vp of [{width:1360,height:900},{width:390,height:844}]){
 const page=await (await b.newContext({viewport:vp,locale:'tr-TR'})).newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});const errs=[];page.on('pageerror',e=>errs.push(e.message));
 await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));
 await page.setInputFiles('#file',path.join(__dirname,'1_satis.csv'));await page.waitForSelector('#app:not([hidden])');
 await page.evaluate(()=>{try{STATE.ix.asked=true;MODEL.ixAsked=true;ixSave()}catch(e){}});
 await page.click('#modes button[data-m="ozet"]');await page.waitForTimeout(300);
 const lead0=await page.locator('.oz-lead').innerText();
 await page.locator('.oz-three .oz-bar').nth(2).click();await page.waitForTimeout(300);
 const lead1=await page.locator('.oz-lead').innerText();const f1=await page.evaluate(()=>JSON.stringify(Object.fromEntries(Object.entries(STATE.filters).map(([k,v])=>[k,[...v]]))));
 await page.locator('.oz-t tbody tr').first().click();await page.waitForTimeout(300);
 const f2=await page.evaluate(()=>JSON.stringify(Object.fromEntries(Object.entries(STATE.filters).map(([k,v])=>[k,[...v]]))));
 // rol düzeltme
 await page.evaluate(()=>{STATE.filters={};OZ.ov={main:'Adet'};renderAll()});await page.waitForTimeout(300);
 const lead2=await page.locator('.oz-lead').innerText();
 const ov=await page.evaluate(()=>document.documentElement.scrollWidth>innerWidth);
 console.log(vp.width,{lead0,lead1,f1,f2,lead2,ov,errs});
 await page.screenshot({path:path.join(__dirname,'shot_click_'+vp.width+'.png'),fullPage:true});
 }
 await b.close();})();
