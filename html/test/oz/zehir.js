const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch();const ctx=await b.newContext({viewport:{width:1350,height:860},locale:'tr-TR'});const page=await ctx.newPage();
 const errs=[];page.on('pageerror',e=>errs.push(e.message));
 const url='file://'+path.join(__dirname,'..','..','dist','Otopano.html');
 const gez=async()=>{await page.setInputFiles('#file',path.join(__dirname,'1_satis.csv'));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(700);
   for(const m of ['pano','ozet','rep','perf','fx','match','tools','scen']){await page.evaluate(m=>setMode(m),m);await page.waitForTimeout(350)}};
 await page.goto(url);await gez();
 // kayıt üret: yer imi, senaryo, şablon
 await page.evaluate(()=>{try{bmSave([{name:'Görünüm',filters:{'Şehir':['İstanbul']}}])}catch(e){};try{scSave([{name:'S1',steps:[{type:'sum'}]}])}catch(e){};try{OZ.tpl='satis';ozTplSave()}catch(e){}});
 for(const kip of ['oznitelik','metin']){
  const n=await page.evaluate(kip=>{let n=0;const z=v=>{n++;const b=`<img src=x id="zz${n}" onerror="window.__x=(window.__x||0)+1">`;return kip==='oznitelik'?`"'>`+b:v+b};
    const gez=x=>typeof x==='string'?z(x):Array.isArray(x)?x.map(gez):x&&typeof x==='object'?Object.fromEntries(Object.entries(x).map(([k,v])=>[k,gez(v)])):x;
    for(let i=0;i<localStorage.length;i++){const k=localStorage.key(i),v=localStorage.getItem(k);try{localStorage.setItem(k,JSON.stringify(gez(JSON.parse(v))))}catch(e){localStorage.setItem(k,z(v))}}return n},kip);
  await page.goto(url);await gez();
  const r=await page.evaluate(()=>({x:window.__x||0,dom:document.querySelectorAll('img[id^=zz]').length}));
  console.log(kip,'zehirlenen',n,'çalışan',r.x,'DOM\'a giren',r.dom);
 }
 console.log('hata',errs.slice(0,3));await b.close()})();
