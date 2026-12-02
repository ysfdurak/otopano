const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch();const R=[];
 for(const vp of [{width:1350,height:860},{width:390,height:844}]){
 const page=await (await b.newContext({viewport:vp,locale:'tr-TR'})).newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});const errs=[];page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});
 await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));
 const meas=async(name)=>{const m=await page.evaluate(()=>{const vis=e=>{const r=e.getBoundingClientRect();const s=getComputedStyle(e);return r.width>0&&r.height>0&&s.visibility!=='hidden'&&s.display!=='none'};
   const ctr=[...document.querySelectorAll('button,a[href],input,select,textarea,[role=button]')].filter(vis);
   const first=ctr.filter(e=>{const r=e.getBoundingClientRect();return r.top<innerHeight&&r.bottom>0});
   const txt=document.body.innerText;return {h:document.documentElement.scrollHeight,words:txt.split(/\s+/).length,controls:ctr.length,firstScreen:first.length,firstLabels:first.slice(0,25).map(e=>(e.innerText||e.value||e.getAttribute('aria-label')||e.title||e.type||'').trim().slice(0,28)),ov:document.documentElement.scrollWidth>innerWidth+1}});
   R.push({vp:vp.width,name,...m});await page.screenshot({path:path.join(__dirname,'ux',vp.width+'_'+name+'.png')});};
 await meas('giris');
 await page.setInputFiles('#file',path.join(__dirname,'1_satis.csv'));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(800);
 await meas('yukleme_sonrasi');
 const modes=await page.$$eval('#modes button',bs=>bs.map(b=>[b.dataset.m,b.innerText.trim()]));
 R.push({vp:vp.width,modes});
 for(const [m] of modes){await page.click('#modes button[data-m="'+m+'"]').catch(()=>{});await page.waitForTimeout(700);await meas('mod_'+m);
   const tabs=await page.$$eval('nav button, .tabs button, [role=tab]',bs=>bs.filter(b=>b.offsetParent).map(b=>b.innerText.trim()).filter(Boolean));R.push({vp:vp.width,mode:m,tabs});}
 R.push({vp:vp.width,errs:errs.slice(0,5)});
 }
 console.log(JSON.stringify(R,null,0).replace(/\},\{/g,'},\n{'));await b.close();})();
