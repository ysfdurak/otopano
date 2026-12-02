const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch();
 for(const f of process.argv.slice(2)){
  const ctx=await b.newContext({viewport:{width:1360,height:950},locale:'en-US',acceptDownloads:true});const page=await ctx.newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});const errs=[];
  page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});
  await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));
  console.log('START',await page.evaluate(()=>document.querySelector('#drop h1').innerText+' | '+LANG));
  await page.setInputFiles('#file',path.join(__dirname,f));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(500);
  await page.evaluate(()=>{try{STATE.ix.asked=true;MODEL.ixAsked=true;ixSave()}catch(e){}});
  await page.screenshot({path:path.join(__dirname,'en_pano_'+f.replace(/\..*/,'')+'.png')});
  await page.click('#modes button[data-m="ozet"]');await page.waitForTimeout(500);
  const r=await page.evaluate(()=>({roles:document.querySelector('.oz-roles summary')?.innerText,lead:document.querySelector('.oz-lead')?.innerText,cards:[...document.querySelectorAll('.oz-card')].map(c=>c.innerText.replace(/\n/g,' | '))}));
  console.log('=== '+f);console.log(JSON.stringify(r,null,1));
  /* Kalan Türkçe metinler */
  const tr=await page.evaluate(()=>{const out=new Set();const w=document.createTreeWalker(document.body,NodeFilter.SHOW_TEXT);let n;while((n=w.nextNode())){const t=n.nodeValue.trim();if(!t||n.parentElement.closest('script,style,[hidden]'))continue;if(/[çğıöşüÇĞİÖŞÜ]/.test(t))out.add(t.slice(0,80))}return [...out]});
  console.log('TURKCE KALAN',tr.length,JSON.stringify(tr.slice(0,40)));
  await page.screenshot({path:path.join(__dirname,'en_ozet_'+f.replace(/\..*/,'')+'.png'),fullPage:true});
  const [dl]=await Promise.all([page.waitForEvent('download'),page.click('.oz-xl')]);
  await dl.saveAs(path.join(__dirname,'out','en_'+f.replace(/\..*/,'')+'.xlsx'));
  if(errs.length)console.log('HATALAR',errs);
  await ctx.close();
 }
 await b.close();})();
