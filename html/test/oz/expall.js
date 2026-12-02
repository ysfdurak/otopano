/* Her sekmedeki görünür "Excel'e aktar" düğmelerine basar, inen dosyaları kaydeder (TR ve EN) */
const {chromium}=require('playwright');const path=require('path');const fs=require('fs');
const OUT=process.env.OUT;const files=process.argv.slice(2);
(async()=>{const b=await chromium.launch();let n=0;const errs=[];
for(const loc of ['tr-TR','en-US'])for(const f of files){
 const ctx=await b.newContext({locale:loc,acceptDownloads:true,viewport:{width:1350,height:900}});const page=await ctx.newPage();
 await page.addInitScript(()=>{window.OTO_TEST_PANO=1});page.on('pageerror',e=>errs.push(f+' '+e.message));
 await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));await page.setInputFiles('#file',path.join(__dirname,f));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(500);
 for(const m of ['pano','ozet','rep','perf']){
  await page.evaluate(m=>setMode(m),m);await page.waitForTimeout(700);
  if(m==='rep'){const ok=await page.evaluate(()=>{const b=[...document.querySelectorAll('#repPanel button,.rep button')].find(x=>x.offsetParent&&/Satış|Sales|Yönetici|Management|Genel|General/.test(x.textContent));if(b){b.click();return true}return false});await page.waitForTimeout(800)}
  const save=async(tag,fn,arg)=>{try{const [d]=await Promise.all([page.waitForEvent('download',{timeout:20000}),page.evaluate(fn,arg)]);const o=path.join(OUT,`${loc}_${f.replace(/\W/g,'_')}_${tag}_${n++}.xlsx`);await d.saveAs(o);console.log('indi',path.basename(o))}catch(e){errs.push(`${loc} ${f} ${tag}: ${e.message.split('\n')[0]}`)}};
  if(m==='pano'){await save('pano',()=>{exportDashboardXlsx()});continue}
  if(m==='rep'){for(const r of ['satis','hedef','finans','ik','stok']){await save('rep_'+r,r=>{try{repDownload(REPORTS.find(x=>x.id===r))}catch(e){console.error(e)}},r)}continue}
  const btns=await page.$$('button');
  for(const bt of btns){const t=(await bt.textContent()||'').trim();if(!/^(Excel'e aktar|Export to Excel)/.test(t))continue;if(!(await bt.isVisible()))continue;
   try{const [d]=await Promise.all([page.waitForEvent('download',{timeout:15000}),bt.click()]);const fn=path.join(OUT,`${loc}_${f.replace(/\W/g,'_')}_${m}_${n++}.xlsx`);await d.saveAs(fn);console.log('indi',path.basename(fn))}catch(e){errs.push(`${loc} ${f} ${m} '${t}': ${e.message.split('\n')[0]}`)}
   if(m==='pano'){await page.evaluate(()=>{const b=[...document.querySelectorAll('button')].find(x=>x.offsetParent&&/Dışa aktar|Export/.test(x.textContent));b&&b.click()});await page.waitForTimeout(300)}
  }
 }
 await ctx.close()}
console.log('hata',errs);await b.close()})();
