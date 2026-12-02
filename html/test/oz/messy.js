/* İnternetten alınmış dağınık veri (ERROR, UNKNOWN, boşluklar): Özet, Pano ve Excel'e aktarma
   Veri depoya konmaz (kendi lisansı var). İndirme: Kaggle "Cafe Sales - Dirty Data for Cleaning Training"
   (dirty_cafe_sales.csv) ya da GitHub'daki kopyaları; dosyayı messy/ klasörüne koy ya da yolunu argüman ver. */
const {chromium}=require('playwright');const path=require('path');const fs=require('fs');
const OUT=path.join(__dirname,'out','messy');fs.mkdirSync(OUT,{recursive:true});
const files=process.argv.slice(2).length?process.argv.slice(2):[path.join(__dirname,'messy','dirty_cafe_sales.csv')];
(async()=>{const b=await chromium.launch();
for(const loc of ['en-US','tr-TR'])for(const f of files){
  const ctx=await b.newContext({viewport:{width:1350,height:900},locale:loc,acceptDownloads:true});const page=await ctx.newPage();const errs=[];
  page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});
  await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));
  await page.setInputFiles('#file',f);await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(900);
  const nm=path.basename(f).replace(/\W+/g,'_');
  const side=await page.evaluate(()=>STATE.columns.map(c=>`${c.name}:${c.type}${c.missing?' bos'+c.missing:''}`).join(' | '));
  const kpi=await page.evaluate(()=>{setMode('pano');return ''});await page.waitForTimeout(500);
  const pano=await page.evaluate(()=>({kpi:document.querySelector('#kpis').innerText.replace(/\n/g,' / '),charts:[...document.querySelectorAll('#sheet .card h3, #sheet h3')].map(h=>h.innerText).slice(0,12)}));
  await page.screenshot({path:path.join(OUT,`${loc}_${nm}_pano.png`)});
  await page.evaluate(()=>setMode('ozet'));await page.waitForTimeout(500);
  const oz=await page.evaluate(()=>({roles:(document.querySelector('.oz-roles summary')||{}).innerText,lead:(document.querySelector('.oz-lead')||{}).innerText,notes:[...document.querySelectorAll('.oz .caption')].map(x=>x.innerText).slice(0,4),cards:[...document.querySelectorAll('.oz-card')].map(c=>c.innerText.replace(/\n/g,' / ')),alerts:[...document.querySelectorAll('.oz-alert')].map(a=>a.innerText.replace(/\n/g,' ')).slice(0,6)}));
  await page.screenshot({path:path.join(OUT,`${loc}_${nm}_ozet.png`),fullPage:true});
  const dl=page.waitForEvent('download');await page.click('.oz-xl');const d=await dl;await d.saveAs(path.join(OUT,`${loc}_${nm}_ozet.xlsx`));
  console.log('=====',loc,nm,'\nSUTUN',side,'\nPANO',JSON.stringify(pano),'\nOZET',JSON.stringify(oz,null,1),'\nHATA',errs);
  await ctx.close();
}
await b.close()})();
