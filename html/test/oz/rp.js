/* Başlıklı ve başlıksız (genel adlı) aynı verilerde hazır panolar ve raporlar aynı sütunları seçiyor mu */
const {chromium}=require('playwright');const path=require('path');
const files=process.argv.slice(2).length?process.argv.slice(2):['1_satis.csv','2_toplama.csv','3_stok.xlsx','4_stok_haftalik.csv','5_ik.csv','6_kisa_donem.csv'];
(async()=>{const b=await chromium.launch();let same=0,diff=0;const errs=[];
 const run=async f=>{const page=await (await b.newContext({locale:'tr-TR'})).newPage();await page.addInitScript(()=>{window.OTO_TEST_PANO=1});page.on('pageerror',e=>errs.push(f+': '+e.message));
  await page.goto('file://'+(process.env.DIST||path.join(__dirname,'..','..','dist','Otopano.html')));
  await page.setInputFiles('#file',path.join(__dirname,f));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(500);
  const r=await page.evaluate(()=>{const ix=n=>n==null?'-':STATE.columns.findIndex(c=>c.name===n);const K=['x','x2','x3','y','y2'];
    const sig=sp=>(sp.k||sp.type)+'('+K.filter(k=>sp[k]!==undefined).map(k=>k+'='+ix(sp[k])).join(',')+')';
    const o={auto:autoSpecs().map(sig).join(' ')};
    DASHBOARDS.forEach(d=>{o['D:'+d.id]=recipeSpecs(d.words,d.dims,d.kinds,d.m,d.dr).map(sig).join(' ')});
    REPORTS.forEach(r=>{try{o['R:'+r.id]=repSections(r.id).map(s=>s.sp?sig(s.sp):(s.h+(s.txt&&/Uyarı|gerekir/.test(s.h+s.txt)?'!':''))).join(' ')}catch(e){o['R:'+r.id]='HATA '+e.message}});
    o.goal=(rpGoal(rankColumns().measures[0])||{}).name||'-';o.main=(rankColumns().measures[0]||{}).name;o.age=(rpAge()||{}).name||'-';
    return o});await page.close();return r};
 for(const f of files){const a=await run(f),g=await run('g_'+f);
   console.log(`\n== ${f}  ana: ${a.main} / ${g.main}  plan: ${a.goal} / ${g.goal}  yaş: ${a.age} / ${g.age}`);
   for(const k of Object.keys(a)){if(['goal','main','age'].includes(k))continue;if(a[k]===g[k])same++;else{diff++;console.log(' FARK',k,'\n   başlıklı:',a[k],'\n   genel   :',g[k])}}}
 console.log('\naynı',same,'farklı',diff,'hata',errs);await b.close()})();
