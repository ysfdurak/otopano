/* OTO-05: elindeki dosyanın sürümü Diğer menüsünde yazar (TR/EN), numara package.json ve DURUM.md ile aynıdır.
   Pano ana kartı: sayı ("154,2 bin", "₺333,7 bin") tek satırda kalır. Açılış sayfasının .hero kuralı karta da uyuyor, kartı iki
   sütuna bölüyordu; 1280 pikselde sayı üç satıra iniyordu (24 Aralık 2026). */
const {chromium}=require('playwright');const path=require('path'),fs=require('fs');
const K=path.join(__dirname,'..'),pkg=JSON.parse(fs.readFileSync(path.join(K,'package.json'))),lock=JSON.parse(fs.readFileSync(path.join(K,'package-lock.json')));
const [y,a,g]=pkg.surumTarihi.split('-');let bad=0;const ok=(c,t,x)=>{if(!c)bad++;console.log((c?'ok   ':'HATA ')+t+(c?'':' → '+JSON.stringify(x)))};
(async()=>{const b=await chromium.launch();
ok(lock.version===pkg.version&&lock.packages[''].version===pkg.version,'kilit dosyası aynı sürümde',lock.version);
const durum=fs.readFileSync(path.join(K,'..','DURUM.md'),'utf8').match(/\*\*Sürüm\*\* \| ([\d.]+)/);ok(durum&&durum[1]===pkg.version,'DURUM.md aynı sürümde',durum&&durum[1]);
const bas=fs.readFileSync(path.join(K,'..','dist','Otopano.bas'),'utf8');ok(bas.includes(`OtoSurumNo = "${pkg.version} - ${g}.${a}.${y}"`),'eklentide aynı sürüm ve tarih');
ok(bas.includes('id=""otoSurum"" label=""" & OtoSurumNo()')&&(bas.match(/OtoSurumNo\(\)/g)||[]).length>=3,'şerit ve "Yeni sürüm var mı?" aynı numarayı söyler');
for(const [dil,bekle] of [['tr',`Sürüm ${pkg.version} · ${g}.${a}.${y}`],['en',`Version ${pkg.version} · ${+g} ${['Jan','Feb','Mar','Apr','May','Jun','Jul','Aug','Sept','Oct','Nov','Dec'][+a-1]} ${y}`]]) for(const w of [1280,390]){
 const p=await b.newPage({locale:dil==='tr'?'tr-TR':'en-GB',viewport:{width:w,height:900}});await p.goto('file://'+path.join(K,'dist','Otopano.html'));
 const acilis=await p.evaluate(()=>{const e=document.querySelector('.landing-hero');return e?getComputedStyle(e).gridTemplateColumns.split(' ').length:0});ok(acilis===(w>900?2:1),`${dil} ${w}: açılış sayfası düzeni duruyor`,acilis);
 await p.setInputFiles('#file',path.join(__dirname,'oz','6_kisa_donem.csv'));await p.waitForSelector('#app:not([hidden])');await p.evaluate(()=>setMode('pano'));await p.waitForSelector('.kpi.hero .v');
 for(const v of [null,'₺333,7 bin','−₺1.234,5 Mn']){const s=await p.evaluate(v=>{const e=document.querySelector('.kpi.hero .v');if(v) e.textContent=v;const r=document.createRange();r.selectNodeContents(e);
   return {yazi:e.textContent,satir:new Set([...r.getClientRects()].map(x=>Math.round(x.top))).size,tasma:e.scrollWidth-e.clientWidth}},v);ok(s.satir===1&&s.tasma<=1,`${dil} ${w}: ana kart sayısı tek satır (${s.yazi})`,s)}
 await p.click('#ddMore summary');const s=await p.locator('#surum').innerText();ok(s===bekle,`${dil} ${w}: Diğer menüsünde sürüm`,[s,bekle]);
 await p.keyboard.press('Escape');for(const m of ['pano','ozet']){await p.evaluate(m=>{document.querySelectorAll('details.dd').forEach(d=>d.open=false);setMode(m)},m);
  for(const id of ['ddMore','ddExport']){if(!await p.locator('#'+id+' summary').isVisible()) continue;await p.click(`#${id} summary`);
   const r=await p.evaluate(id=>{const d=document.getElementById(id),r=d.querySelector('.ddm').getBoundingClientRect();d.open=false;return [Math.round(r.left),Math.round(r.right),innerWidth]},id);ok(r[0]>=0&&r[1]<=r[2],`${dil} ${w} ${m}: ${id} menüsü ekranda`,r)}}
 await p.close()}
await b.close();console.log(bad?bad+' HATA':'TAMAM');process.exit(bad?1:0)})();
