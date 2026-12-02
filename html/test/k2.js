const {chromium}=require('playwright');const path=require('path');const fs=require('fs');const SHOT=path.join(__dirname,'shots');
(async()=>{const b=await chromium.launch();const page=await (await b.newContext({viewport:{width:1440,height:950},locale:'tr-TR',acceptDownloads:true})).newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});
 const errs=[],net=[];page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});page.on('request',r=>{if(!/^(file|data|blob):/.test(r.url()))net.push(r.url())});
 await page.goto('file://'+path.join(__dirname,'..','dist','Otopano.html')+'#tumformuller');
 // Il, ulke, hedef sutunlu veri
 const csv=['Tarih;Şehir;Ülke;Kategori;Kanal;Adet;Tutar;Hedef'];let s=7;const rnd=()=>{s=(s*1664525+1013904223)>>>0;return s/4294967296};
 const il=['İstanbul','Ankara','İzmir','Bursa','Adana','Konya'],ul=['Türkiye','Almanya','Fransa','İtalya','Japonya'],ka=['A','B','C','D'],kn=['Web','Bayi','Mağaza'];
 for(let i=0;i<900;i++){const d=new Date(Date.UTC(2023,0,1)+i*864e5);const t=Math.round(rnd()*9000+100);csv.push(`${String(d.getUTCDate()).padStart(2,'0')}.${String(d.getUTCMonth()+1).padStart(2,'0')}.${d.getUTCFullYear()};${il[i%6]};${ul[i%5]};${ka[i%4]};${kn[i%3]};${1+i%17};${t};${Math.round(t*.9+500)}`)}
 fs.writeFileSync(path.join(__dirname,'out','k2.csv'),csv.join('\n'));
 await page.setInputFiles('#file',path.join(__dirname,'out','k2.csv'));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(400);
 await page.evaluate(()=>{STATE.ix.asked=true;MODEL.ixAsked=true;ixSave();renderAll()});
 const cat=await page.evaluate(()=>({k2:Object.keys(K2).length,dash:DASHBOARDS.length,rep:REPORTS.length,g:[...new Set(Object.values(K2).map(d=>d.g))],types:Object.keys(TYPE_NAMES).length}));console.log(JSON.stringify(cat));
 // Her k2 turu: varsayilan ile ciz
 const res=await page.evaluate(()=>{const out=[];const mask=computeMask(null);
   Object.keys(K2).forEach(k=>{const o=k2Default(k,{});if(!o){out.push([k,'UYGUN DEGIL']);return}
     try{const sp=mkSpec(o);const bb=buildChart(sp,mask,'t'+k);if(bb.title!==specTitle(sp))out.push([k,'BASLIK',bb.title,specTitle(sp)]);out.push([k,bb.empty?'BOS':'ok',bb.title.slice(0,46),!!bb.table,!!bb.xl])}catch(e){out.push([k,'HATA',e.message])}});
   return out});
 res.forEach(r=>{if(r[1]!=='ok'||!r[3])console.log(JSON.stringify(r))});console.log('tur',res.length,'ok',res.filter(r=>r[1]==='ok').length);
 // Panoya hepsini koy
 await page.evaluate(()=>{STATE.specs=Object.keys(K2).map(k=>k2Default(k,{})).filter(Boolean).map(mkSpec);markCustom();renderAll()});await page.waitForTimeout(900);
 console.log('panel',await page.locator('.panel').count(),'cizilemedi',await page.locator('.panel h3:has-text("çizilemedi")').count());
 await page.screenshot({path:SHOT+'/k2_all.png',fullPage:true});
 // Bagimsiz: selale toplam, pareto kumulatif, pasta
 const chk=await page.evaluate(()=>{const X=STATE.byName.get('Kategori'),Y=STATE.byName.get('Tutar'),o={};X.values.forEach((k,i)=>{o[k]=(o[k]||0)+Y.values[i]});const tot=Object.values(o).reduce((a,b)=>a+b,0);
   const pa=charts.get('c'+STATE.specs.find(s=>s.k==='pareto').id),w=charts.get('c'+STATE.specs.find(s=>s.k==='waterfall').id),st=charts.get('c'+STATE.specs.find(s=>s.k==='stack100C').id);
   return {tot,x:STATE.specs.find(s=>s.k==='pareto').x,wfEnd:w.data.datasets[0].data.at(-1)[1],paretoLast:pa.data.datasets[1].data.at(-1),sum100:st.data.datasets.reduce((a,d)=>a+d.data[0],0)}});console.log(JSON.stringify(chk));
 const py=await page.evaluate(()=>{const c=STATE.specs.find(s=>s.k==='pareto').x;const X=STATE.byName.get(c),Y=STATE.byName.get('Tutar');let t=0;Y.values.forEach((v,i)=>{if(X.values[i]!==null)t+=v});return t});console.log('selale==toplam',Math.abs(chk.wfEnd-py)<1e-6,Math.abs(chk.paretoLast-100)<1e-6,Math.abs(chk.sum100-100)<1e-6);
 // Liste
 console.log('liste',await page.evaluate(()=>{const a=allCandidates();const s=a.map(x=>x.title);const bad=[];for(let i=0;i<a.length;i+=Math.ceil(a.length/300)){try{const t=buildChart(mkSpec({...a[i].s}),computeMask(null),'q').title;if(t!==a[i].title&&!a[i].s.split)bad.push([a[i].title,t])}catch(e){bad.push([a[i].title,e.message])}}return [a.length,CAND_CACHE.cut,bad.slice(0,6),new Set(a.map(x=>x.kind)).size]}));
 // Dashboard ve rapor
 await page.click('#modes button[data-m="rep"]');await page.waitForTimeout(400);await page.screenshot({path:SHOT+'/rep1.png',fullPage:true});
 for(const r of ['Aylık performans','Dönem karşılaştırma','En iyi ve en kötü','Kırılım raporu','Özet tablo','Hedef ve gerçekleşen','Veri kalitesi','Yönetim özeti']){await page.click(`#repPanel .chip:has-text("${r}")`);await page.waitForTimeout(250);console.log(r,await page.locator('#repPage h2').count(),await page.locator('#repPage .finding:has-text("uygun sütun")').count(),await page.locator('#repPage canvas').count())}
 const [d]=await Promise.all([page.waitForEvent('download'),page.click('#repPanel button:has-text("Excel\'e aktar")')]);console.log('rapor indir',d.suggestedFilename());
 for(const n of ['Genel özet','Yönetim panosu','Satış panosu','Finans panosu','Operasyon panosu','İnsan kaynakları panosu','Stok panosu','Bölge panosu']){await page.click('#modes button[data-m="rep"]');await page.waitForTimeout(150);await page.click(`.repdash .chip:has-text("${n}")`);await page.waitForTimeout(400);console.log(n,await page.locator('.panel').count(),await page.locator('.panel h3:has-text("çizilemedi")').count())}
 // Excel disa aktar ve mobil
 await page.evaluate(()=>{STATE.specs=Object.keys(K2).map(k=>k2Default(k,{})).filter(Boolean).map(mkSpec);markCustom();renderAll()});await page.waitForTimeout(600);
 const [d2]=await Promise.all([page.waitForEvent('download'),page.click('#exportPano')]);await d2.saveAs(path.join(__dirname,'out','k2_pano.xlsx'));console.log('excel',d2.suggestedFilename());
 // Hover, tikla
 const tm=page.locator('.k2svg g').first();await tm.scrollIntoViewIfNeeded();await tm.hover();await page.waitForTimeout(80);console.log('agac ipucu',(await page.locator('#chartTip').innerText()).replace(/\n/g,' '));await tm.click();await page.waitForTimeout(120);console.log('menu',await page.locator('#chartMenu').innerText().catch(()=>''));await page.keyboard.press('Escape');
 await page.setViewportSize({width:390,height:800});await page.waitForTimeout(400);console.log('mobil',await page.evaluate(()=>[document.documentElement.scrollWidth,innerWidth]));
 console.log('HATALAR',errs.slice(0,8),'AG',net);await b.close()})().catch(e=>{console.error(e);process.exit(1)});
