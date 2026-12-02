const {chromium}=require('playwright');const path=require('path');
const plan={'1_satis.csv':'satis','2_toplama.csv':'depo','3_stok.xlsx':'stok','4_stok_haftalik.csv':'stok','5_ik.csv':'ik','6_kisa_donem.csv':'satis','9_kargo.xlsx':'teslimat','g_2_toplama.csv':'depo','g_1_satis.csv':'satis'};
(async()=>{const b=await chromium.launch();
 const files=process.argv.slice(2).length?process.argv.slice(2):Object.keys(plan);
 for(const f of files){
  const ctx=await b.newContext({viewport:{width:1360,height:950},locale:'tr-TR',acceptDownloads:true});const page=await ctx.newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});const errs=[];
  page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});
  await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));
  await page.setInputFiles('#file',path.join(__dirname,f));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(300);
  await page.evaluate(()=>{try{STATE.ix.asked=true;MODEL.ixAsked=true;ixSave()}catch(e){};try{localStorage.clear()}catch(e){}});
  await page.click('#modes button[data-m="ozet"]');await page.waitForTimeout(300);
  await page.click('.oz-modeb:nth-child(2)');await page.waitForTimeout(300);
  const fits=await page.evaluate(()=>[...document.querySelectorAll('.oz-tcard')].map(c=>c.querySelector('b').innerText+': '+c.querySelector('em').innerText));
  console.log('=== '+f);console.log(fits.join(' | '));
  const id=plan[f];
  const idx=await page.evaluate(id=>[...document.querySelectorAll('.oz-tcard b')].findIndex(b=>b.innerText===OZ_TPLS.find(t=>t.id===id).name),id);
  await page.click(`.oz-tcard:nth-child(${idx+1})`);await page.waitForTimeout(300);
  const map=await page.evaluate(()=>[...document.querySelectorAll('.oz-map tr')].map(r=>r.querySelector('th').innerText+' = '+(r.querySelector('select').value||'—')+' ('+r.querySelector('td.caption').innerText+')'));
  console.log(map.join('\n'));
  await page.screenshot({path:path.join(__dirname,'shot_map_'+f.replace(/\..*/,'')+'.png'),fullPage:true});
  await page.click('.oz-map ~ .fxactions .btn.main, .fxactions .btn.main');await page.waitForTimeout(500);
  const r=await page.evaluate(()=>({title:document.querySelector('.oz-title')?.innerText,lead:document.querySelector('.oz-lead')?.innerText,cards:[...document.querySelectorAll('.oz-card')].map(c=>c.innerText.replace(/\n/g,' | '))}));
  console.log('TITLE',r.title);console.log('LEAD',r.lead);r.cards.forEach(c=>console.log('CARD',c));
  await page.screenshot({path:path.join(__dirname,'shot_tpl_'+f.replace(/\..*/,'')+'.png'),fullPage:true});
  const [dl]=await Promise.all([page.waitForEvent('download'),page.click('.oz-xl')]);
  await dl.saveAs(path.join(__dirname,'out','tpl_'+f.replace(/\..*/,'')+'.xlsx'));
  /* hafıza: sayfayı yeniden açınca şablon kendiliğinden gelmeli */
  await page.reload();await page.setInputFiles('#file',path.join(__dirname,f));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(300);
  await page.evaluate(()=>{try{STATE.ix.asked=true;MODEL.ixAsked=true;ixSave()}catch(e){}});
  await page.click('#modes button[data-m="ozet"]');await page.waitForTimeout(300);
  console.log('HAFIZA',await page.evaluate(()=>document.querySelector('.oz-title')?.innerText));
  if(errs.length)console.log('HATALAR',errs);
  await ctx.close();
 }
 await b.close();})();
