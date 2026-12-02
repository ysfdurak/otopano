const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch();
 const files=process.argv.slice(2).length?process.argv.slice(2):['1_satis.csv','2_toplama.csv','3_stok.xlsx','4_stok_haftalik.csv','5_ik.csv','6_kisa_donem.csv'];
 for(const f of files){
  const ctx=await b.newContext({viewport:{width:1360,height:950},locale:'tr-TR'});const page=await ctx.newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});const errs=[];
  page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});
  await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));
  await page.setInputFiles('#file',path.join(__dirname,f));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(300);
  await page.evaluate(()=>{try{STATE.ix.asked=true;MODEL.ixAsked=true;ixSave()}catch(e){}});
  await page.click('#modes button[data-m="ozet"]');await page.waitForTimeout(400);
  const r=await page.evaluate(()=>({roles:document.querySelector('.oz-roles summary')?.innerText,lead:document.querySelector('.oz-lead')?.innerText,
    cards:[...document.querySelectorAll('.oz-card')].map(c=>c.innerText.replace(/\n/g,' | ')),
    sec:[...document.querySelectorAll('.oz-sec h3')].map(h=>h.innerText),alerts:[...document.querySelectorAll('.oz-alert')].map(a=>a.innerText.replace(/\n/g,' ')).slice(0,4),
    notes:[...document.querySelectorAll('#ozetPanel .oz > p.caption')].map(p=>p.innerText),rows:document.querySelectorAll('.oz-t tbody tr').length,
    overflow:document.documentElement.scrollWidth>innerWidth}));
  console.log('=== '+f);console.log(JSON.stringify(r,null,1));if(errs.length)console.log('HATALAR',errs);
  await page.screenshot({path:path.join(__dirname,'shot_'+f.replace(/\..*/,'')+'.png'),fullPage:true});
  await ctx.close();
 }
 await b.close();})();
