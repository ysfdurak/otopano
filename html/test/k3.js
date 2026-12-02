const {chromium}=require('playwright');const path=require('path');const fs=require('fs');const SHOT=path.join(__dirname,'shots');
(async()=>{const b=await chromium.launch();const page=await (await b.newContext({viewport:{width:1440,height:950},locale:'tr-TR',acceptDownloads:true})).newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});
 const errs=[],net=[];page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});page.on('request',r=>{if(!/^(file|data|blob):/.test(r.url()))net.push(r.url())});
 await page.goto('file://'+path.join(__dirname,'..','dist','Otopano.html')+'#tumformuller');
 const csv=['Tarih;Bitiş;Şehir;Ülke;Eyalet;Land;Kategori;Kanal;Görev;Durum;Cinsiyet;Yaş;Adet;Tutar;Hedef'];let s=7;const rnd=()=>{s=(s*1664525+1013904223)>>>0;return s/4294967296};
 const il=['İstanbul','Ankara','İzmir','Bursa','Adana','Konya'],ul=['Türkiye','Almanya','Fransa','İtalya','Japonya','İspanya'],ey=['Texas','California','New York','Florida','Ohio'],la=['Bayern','Berlin','Hessen','Sachsen'],ka=['A','B','C','D'],kn=['Web','Bayi','Mağaza'],go=['Tasarım','Kodlama','Test','Yayın','Eğitim'],du=['Açık','Devam','Bitti'],ce=['Kadın','Erkek'];
 const fm=d=>`${String(d.getUTCDate()).padStart(2,'0')}.${String(d.getUTCMonth()+1).padStart(2,'0')}.${d.getUTCFullYear()}`;
 for(let i=0;i<900;i++){const d=new Date(Date.UTC(2023,0,1)+i*864e5),e=new Date(+d+(5+i%40)*864e5);const t=Math.round(rnd()*9000+100);csv.push(`${fm(d)};${fm(e)};${il[i%6]};${ul[i%6]};${ey[i%5]};${la[i%4]};${ka[i%4]};${kn[i%3]};${go[i%5]};${du[i%3]};${ce[i%2]};${20+i%45};${1+i%17};${t};${Math.round(t*.9+500)}`)}
 fs.writeFileSync(path.join(__dirname,'out','k3.csv'),csv.join('\n'));
 await page.setInputFiles('#file',path.join(__dirname,'out','k3.csv'));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(400);
 await page.evaluate(()=>{STATE.ix.asked=true;MODEL.ixAsked=true;ixSave();renderAll()});
 const res=await page.evaluate(()=>{const out=[];const mask=computeMask(null);Object.keys(K2).forEach(k=>{const o=k2Default(k,{});if(!o){out.push([k,'UYGUN DEGIL']);return}try{const sp=mkSpec(o);const bb=buildChart(sp,mask,'t'+k);out.push([k,bb.empty?'BOS:'+bb.finding:'ok',bb.title.slice(0,50)])}catch(e){out.push([k,'HATA',e.message])}});return out});
 res.filter(r=>r[1]!=='ok').forEach(r=>console.log(JSON.stringify(r)));console.log('K2',res.length,'ok',res.filter(r=>r[1]==='ok').length,'grup',await page.evaluate(()=>{const o={};Object.values(K2).forEach(d=>o[d.g]=(o[d.g]||0)+1);return o}));
 console.log('sablon',await page.evaluate(()=>DASHBOARDS.length),'rapor',await page.evaluate(()=>REPORTS.length),'fx',await page.evaluate(()=>Object.keys(FX).length),'liste',await page.evaluate(()=>{const a=allCandidates();return [a.length,CAND_CACHE.cut,new Set(a.map(x=>x.kind)).size]}));
 const nw=['dot','butterfly','varwidth','marimekko','spectrum','density','ecdf','regScatter','corr','gantt','milestone','bottleneck','ring','thermo','targetActual','deltaWf','arrow','stepDelta','forecast','control','roll12','bump','smallMult','season','genCard','genPicto','genAge','kpiRing','kpiSeg','kpiDuo','kpiBars','kpiBelow','kpiArea','kpiGauge','mapEU','mapUS','mapDE'];
 await page.evaluate((nw)=>{STATE.specs=nw.map(k=>k2Default(k,{})).filter(Boolean).map(mkSpec);markCustom();renderAll()},nw);await page.waitForTimeout(1000);
 console.log('panel',await page.locator('.panel').count(),'cizilemedi',await page.locator('.panel h3:has-text("çizilemedi")').count());
 await page.screenshot({path:SHOT+'/k3_all.png',fullPage:true});
 // Bagimsiz
 console.log('kontrol',JSON.stringify(await page.evaluate(()=>{
   const sp=STATE.specs,Y=STATE.byName.get('Tutar'),X=STATE.byName.get('Kategori'),H=STATE.byName.get('Hedef');
   const f=sp.find(s=>s.k==='forecast'),c=charts.get('c'+f.id),n=c.data.datasets[0].data.filter(v=>v!==null).length;
   const reg=sp.find(s=>s.k==='regScatter');const co=pearsonR(STATE.byName.get('Tutar').values,H.values);
   const dw=sp.find(s=>s.k==='deltaWf'),ch=charts.get('c'+dw.id),sd=ch.data.datasets[0].data;
   return {nforecast:n,corrTutarHedef:co,dwStart:sd[0][1],dwEnd:sd[sd.length-1][1],specDW:[dw.x,dw.y,dw.y2]}})));
 // Rapor
 await page.click('#modes button[data-m="rep"]');await page.waitForTimeout(300);
 for(const r of ['Satış raporu','Finans raporu','İnsan kaynakları raporu','Stok raporu','Proje raporu','Genel rapor']){await page.click(`#repPanel .chip:has-text("${r}")`);await page.waitForTimeout(250);console.log(r,await page.locator('#repPage h2').count(),await page.locator('#repPage .finding:has-text("uygun sütun")').count(),await page.locator('#repPage canvas').count())}
 await page.screenshot({path:SHOT+'/rep_g.png',fullPage:true});
 for(const n of ['Pazarlama panosu','Müşteri panosu','Üretim panosu','Proje panosu','Satın alma panosu']){await page.click('#modes button[data-m="rep"]');await page.waitForTimeout(150);await page.click(`.repdash .chip:has-text("${n}")`);await page.waitForTimeout(350);console.log(n,await page.locator('.panel').count(),await page.locator('.panel h3:has-text("çizilemedi")').count())}
 await page.evaluate((nw)=>{STATE.specs=nw.map(k=>k2Default(k,{})).filter(Boolean).map(mkSpec);markCustom();setMode('pano')},nw);await page.waitForTimeout(500);
 await page.setViewportSize({width:390,height:800});await page.waitForTimeout(400);console.log('mobil',await page.evaluate(()=>[document.documentElement.scrollWidth,innerWidth]));
 await page.setViewportSize({width:1440,height:950});
 // Formuller
 const fx=await page.evaluate(()=>{const g=groupsOn()[0],w=getWS(g);const o={};['sentence','addfix','dedupeIn','patternFind','dateCheck','yearQuarter','monthStart','movingAvg','prevDiff','zscore','outlier','normalize','percentRank','groupShare','groupRank','groupRun','groupCount','margin','contains','bucket','pctOfMax'].forEach(k=>{try{const P={x:FX[k].fields[0].t==='col'?(['sentence','addfix','dedupeIn','patternFind','contains','groupCount'].includes(k)?'Görev':k==='dateCheck'||k==='yearQuarter'||k==='monthStart'?'Tarih':'Tutar'):null,y:'Hedef',g:'Kanal',n:'3',a:'x',b:'y',sep:',',pat:'##'};const b=FX[k].build(P,w);o[k]=[b.header,String(b.value(5)).slice(0,18),b.valueOnly?'-':String(b.formula(7)).slice(0,60)]}catch(e){o[k]=['HATA',e.message]}});return o});
 Object.entries(fx).forEach(([k,v])=>console.log(k,v.join(' | ')));
 console.log('HATALAR',errs.slice(0,8),'AG',net);await b.close()})().catch(e=>{console.error(e);process.exit(1)});
