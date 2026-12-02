/* Özet ekleri: tek sayfa PDF, görsel, elle hedef, sayının kaynağı, önceki rapor */
const {chromium}=require('playwright');const path=require('path');const fs=require('fs');
const OUT=path.join(__dirname,'out','plus');fs.mkdirSync(OUT,{recursive:true});
const FIX=['1_satis.csv','2_toplama.csv','3_stok.xlsx','4_stok_haftalik.csv','5_ik.csv','6_kisa_donem.csv','7_ara_toplamli.csv','9_kargo.xlsx'];
const pdfPages=b=>(b.toString('latin1').match(/\/Type\s*\/Page[^s]/g)||[]).length;
(async()=>{const b=await chromium.launch();let bad=0;
for(const loc of ['tr-TR','en-US']){
  const ctx=await b.newContext({viewport:{width:1350,height:900},locale:loc,acceptDownloads:true});
  const page=await ctx.newPage();const errs=[];page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});
  await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));
  for(const f of FIX){
    await page.setInputFiles('#file',path.join(__dirname,f));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(700);
    await page.evaluate(()=>setMode('ozet'));await page.waitForTimeout(300);
    const info=await page.evaluate(()=>({cards:document.querySelectorAll('.oz-card').length,x:document.querySelectorAll('.oz-cardx').length,man:!!document.querySelector('.oz-man'),hist:(document.querySelector('.oz-hist')||{}).innerText||''}));
    /* Sayının kaynağı: ilk kart */
    let drill='';
    if(info.x){await page.click('.oz-cardx');await page.waitForTimeout(150);
      drill=await page.evaluate(()=>{const p=document.querySelector('#ozDrill');return p?[...p.querySelectorAll('.oz-calc')].map(x=>x.innerText).join(' | ')+' || rows='+p.querySelectorAll('tbody tr').length:'YOK'});
      await page.keyboard.press('Enter');await page.waitForTimeout(100);
      const closed=await page.evaluate(()=>!document.querySelector('#ozDrill'));if(!closed){bad++;console.log('KAPANMADI',f)}}
    /* Tek sayfa PDF */
    await page.evaluate(()=>{window.__end=ozPrintPrep()});
    await page.emulateMedia({media:'print'});
    const pdf=await page.pdf({preferCSSPageSize:true,printBackground:true});
    await page.emulateMedia({media:'screen'});
    const z=await page.evaluate(()=>{const z=$('ozPrint').style.zoom;window.__end();return z});
    const np=pdfPages(pdf);fs.writeFileSync(path.join(OUT,`${loc}_${f}.pdf`),pdf);
    if(np!==1){bad++;}
    /* Görsel */
    const dl=page.waitForEvent('download',{timeout:8000}).catch(()=>null);
    await page.click('.oz-png');const d=await dl;let png=0;
    if(d){const p=path.join(OUT,`${loc}_${f}.png`);await d.saveAs(p);png=fs.statSync(p).size}else bad++;
    console.log(loc,f,`kart ${info.cards}/${info.x}`,info.man?'elle-hedef':'',`pdf ${np} sayfa zoom ${(+z).toFixed(2)}`,`png ${png}`,'\n   ',drill.slice(0,260),info.hist?'\n    HIST '+info.hist:'');
  }
  /* Elle hedef: 1_satis'te plan sütunu varsa 2_toplama'da dene */
  for(const f of FIX){
    await page.setInputFiles('#file',path.join(__dirname,f));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(500);
    await page.evaluate(()=>setMode('ozet'));await page.waitForTimeout(200);
    if(!await page.$('.oz-man')) continue;
    await page.fill('#ozManInp',loc==='tr-TR'?'1,5 Mn':'1.5M');await page.keyboard.press('Enter');await page.waitForTimeout(200);
    const r=await page.evaluate(()=>({lead:document.querySelector('.oz-lead').innerText,cards:[...document.querySelectorAll('.oz-card')].map(c=>c.innerText.replace(/\n/g,' / ')),val:$('ozManInp').value}));
    console.log('ELLE HEDEF',loc,f,JSON.stringify(r));
    if(!/1[.,]5/.test(r.lead)){bad++;console.log('HEDEF CÜMLEDE YOK')}
    /* Excel'e aktarınca hedef hücresi dolu */
    const dl=page.waitForEvent('download');await page.click('.oz-xl');const d=await dl;await d.saveAs(path.join(OUT,`${loc}_hedef_${f}.xlsx`));
    break;
  }
  /* Önceki rapor: kaydı bir gün geriye al, yeniden yükle */
  await page.evaluate(()=>{for(const k of Object.keys(localStorage))if(k.startsWith('otopano.ozhist.')){const h=JSON.parse(localStorage.getItem(k));h.last.d='2026-11-03';h.last.p=h.last.p||'';h.last.t='12,6 Mn';h.last.v=12.6e6;localStorage.setItem(k,JSON.stringify(h))}});
  await page.setInputFiles('#file',path.join(__dirname,'1_satis.csv'));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(500);
  await page.evaluate(()=>setMode('ozet'));await page.waitForTimeout(200);
  const h=await page.evaluate(()=>(document.querySelector('.oz-hist')||{}).innerText||'YOK');
  console.log('ÖNCEKİ RAPOR',loc,h);if(h==='YOK'){bad++}
  await page.screenshot({path:path.join(OUT,`${loc}_ozet.png`),fullPage:false});
  if(errs.length){bad++;console.log('HATA',errs)}
  await ctx.close();
}
await b.close();console.log(bad?`SORUN ${bad}`:'TAMAM');process.exit(bad?1:0)})();
