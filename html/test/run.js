const {chromium}=require('playwright');const path=require('path');const fs=require('fs');
const FX=path.join(__dirname,'fixtures'),SHOT=path.join(__dirname,'shots');fs.mkdirSync(SHOT,{recursive:true});
const summary=()=>({file:STATE.fileName,N:STATE.N,totals:STATE.totals,dupes:STATE.dupes,
  cols:STATE.columns.map(c=>[c.name,c.type,c.agg,c.missing,c.invalid,c.uniq,c.unit].join('|')),
  notes:STATE.notes.map(n=>n.k+' '+n.t),specs:STATE.specs.map(s=>[s.type,s.x,s.x2||'',s.y||'',s.agg||'',s.split||''].join('/')),
  panels:[...document.querySelectorAll('.panel')].map(p=>p.querySelector('h3').textContent+' >> '+(p.querySelector('.finding')?.textContent||'')),
  kpis:[...document.querySelectorAll('.kpi')].map(k=>k.innerText.replace(/\n/g,' | ')),
  overflow:document.documentElement.scrollWidth>innerWidth});
(async()=>{
  const b=await chromium.launch();
  const ctx=await b.newContext({viewport:{width:1440,height:900},locale:'tr-TR'});
  const page=await ctx.newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});
  const errs=[],net=[];
  page.on('pageerror',e=>errs.push('PAGE '+e.message));
  page.on('console',m=>{if(m.type()==='error')errs.push('CON '+m.text())});
  page.on('request',r=>{if(!r.url().startsWith('file:')&&!r.url().startsWith('data:')&&!r.url().startsWith('blob:'))net.push(r.url())});
  await page.goto('file://'+path.join(__dirname,'..','dist','Otopano.html')+'#tumformuller');
  await page.screenshot({path:SHOT+'/start.png'});
  await page.click('#sample');await page.waitForTimeout(500);
  console.log(JSON.stringify(await page.evaluate(summary),null,1));
  await page.screenshot({path:SHOT+'/sample.png',fullPage:true});
  for(const f of fs.readdirSync(FX)){
    errs.length;
    await page.evaluate(()=>{window.__xss=0;document.getElementById('newFile').click()});
    await page.setInputFiles('#file',path.join(FX,f));await page.waitForTimeout(450);
    const vis=await page.evaluate(()=>!document.getElementById('app').hidden);
    if(!vis){console.log(f,'START SCREEN:',await page.textContent('#error'));continue}
    const s=await page.evaluate(summary);
    console.log('\n=== '+f,JSON.stringify(s,null,0));
    console.log('xss',await page.evaluate(()=>window.__xss));
    await page.screenshot({path:SHOT+'/'+f.replace(/\W/g,'_')+'.png',fullPage:true});
  }
  console.log('ERRORS',errs,'NET',net);
  await b.close();
})();
