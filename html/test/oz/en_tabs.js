const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch();
  const ctx=await b.newContext({viewport:{width:1360,height:950},locale:'en-US'});const page=await ctx.newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});const errs=[];
  page.on('pageerror',e=>errs.push(e.message));
  await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));
  await page.setInputFiles('#file',path.join(__dirname,process.argv[2]||'1_satis.csv'));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(500);
  for(const m of ['pano','ozet','rep','fx','match','tools','perf','scen']){
    await page.evaluate(m=>setMode(m),m);await page.waitForTimeout(600);
    const tr=await page.evaluate(()=>{const out=new Set();const w=document.createTreeWalker(document.body,NodeFilter.SHOW_TEXT);let n;
      while((n=w.nextNode())){const t=n.nodeValue.trim();const pe=n.parentElement;if(!t||pe.closest('script,style')||!pe.offsetParent)continue;if(/[çğıöşüÇĞİÖŞÜ]/.test(t)&&!i18nIsUser(t))out.add(t.slice(0,90))}
      document.querySelectorAll('[title],[placeholder],[aria-label]').forEach(e=>{for(const a of ['title','placeholder','aria-label']){const v=e.getAttribute(a);if(v&&/[çğıöşüÇĞİÖŞÜ]/.test(v)&&!i18nIsUser(v))out.add('@'+v.slice(0,80))}});
      return [...out]});
    console.log('## '+m+' '+tr.length);console.log(tr.slice(0,60).join(' ‖ '));
    await page.screenshot({path:path.join(__dirname,'en_tab_'+m+'.png')});
  }
  if(errs.length)console.log('HATALAR',errs);
 await b.close();})();
