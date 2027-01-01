/* Emin değilse özet kayıt sayısıyla açılır ve adaylar üstte durur (26 Aralık 2026; önce soru ekranı çıkıyordu), eminse "doğru mu?" der; değişim verinin olağan oynamasına göre tartılır (25 Aralık 2026).
   Dosyalar burada üretilir; rastgelelik sabit tohumludur. */
const {chromium}=require('playwright');const path=require('path'),fs=require('fs'),os=require('os');
let hata=0;const ok=(c,m,x)=>{console.log((c?'ok   ':'HATA ')+m+(c?'':' → '+JSON.stringify(x)));if(!c)hata++};
let tohum=7;const rnd=()=>{tohum=(tohum*1103515245+12345)%2147483648;return tohum/2147483648};
const D=fs.mkdtempSync(path.join(os.tmpdir(),'otopano-soru-'));
const yaz=(ad,bas,satir)=>{fs.writeFileSync(path.join(D,ad),'\ufeff'+[bas,...satir].join('\n'));return path.join(D,ad)};
const gun=(y,m,d)=>`${String(d).padStart(2,'0')}.${String(m).padStart(2,'0')}.${y}`;
const para=x=>x.toFixed(2).replace('.',',');
/* 1. Oda numarası: tekrar eden, sık tam sayı; adı ölçü demiyor */
const oda=[];for(let i=0;i<600;i++)oda.push(`${gun(2026,1+Math.floor(i/50),1+i%28)};${['Dahiliye','Göz','KBB'][i%3]};${101+Math.floor(rnd()*360)}`);
const fOda=yaz('oda.csv','Randevu Tarihi;Poliklinik;Oda',oda);
/* 2. Satış: kuruşlu tutar, adı ölçü diyor */
const sat=[];for(let i=0;i<1200;i++)sat.push(`${gun(2026,1+Math.floor(i/100),1+i%28)};${['Marmara','Ege','Akdeniz'][i%3]};${para(200+rnd()*900)}`);
const fSat=yaz('satis.csv','Tarih;Bölge;Tutar',sat);
/* 3. Az kayıt: 6 günde 14 satır, tutarlar çok dağınık */
const az=[];[3,2,2,3,2,2].forEach((n,g)=>{for(let k=0;k<n;k++)az.push(`${gun(2026,12,14+g)};${['A','B'][k%2]};${para(50+rnd()*rnd()*9000)}`)});
const fAz=yaz('az.csv','Tarih;Hat;Tutar',az);
/* 4. Oynak: 12 ay, ay toplamı ±%25 gidip geliyor; son değişim küçük */
const oy=[],kat=[1,1.25,.8,1.2,.78,1.22,.8,1.25,.82,1.2,1,1.04];kat.forEach((k,m)=>{for(let i=0;i<60;i++)oy.push(`${gun(2026,m+1,1+i%28)};${['X','Y'][i%2]};${para(1000*k)}`)});
const fOy=yaz('oynak.csv','Tarih;Kanal;Tutar',oy);
/* 5. Düzenli büyüme: her ay %5; bu "oynak" sayılmamalı */
const bu=[];for(let m=0;m<12;m++)for(let i=0;i<60;i++)bu.push(`${gun(2026,m+1,1+i%28)};${['X','Y'][i%2]};${para(1000*Math.pow(1.05,m))}`);
const fBu=yaz('buyume.csv','Tarih;Kanal;Tutar',bu);
/* 6. Çok aday: altı tam sayı sütunu, adları bir şey söylemiyor */
const cok=[];for(let i=0;i<400;i++)cok.push(`${gun(2026,1+Math.floor(i/40),1+i%28)};${['K1','K2','K3'][i%3]};${[1,2,3,4,5,6].map(k=>Math.floor(10+rnd()*k*300)).join(';')}`);
const fCok=yaz('cok.csv','Tarih;Grup;A1;B2;C3;D4;E5;F6',cok);
/* 7. Aynı adlı sütun, farklı yapıda iki tablo: karar sütun adına göre hatırlanmalı */
const g1=[],g2=[];for(let i=0;i<300;i++){g1.push(`${gun(2026,1+Math.floor(i/30),1+i%28)};${['A','B'][i%2]};${Math.floor(rnd()*400)}`);g2.push(`${gun(2026,1+Math.floor(i/30),1+i%28)};${['X','Y','Z'][i%3]};${1+Math.floor(rnd()*12)};${Math.floor(rnd()*400)}`)}
const fG1=yaz('giris1.csv','Tarih;Grup;Giriş',g1),fG2=yaz('giris2.csv','Gün;Şube;Kasa;Giriş',g2);
/* 8. Farklı yapıda üç sayfa: pano adı sayfa adından gelmeli */
const XL=require('@e965/xlsx');const wb=XL.utils.book_new();
[['Randevu',['Tarih','Poliklinik','Oda']],['Dolaplar',['Tarih','Şube','Dolap']],['Raflar',['Tarih','Depo','Raf']]].forEach(([ad,bas])=>{const r=[bas];for(let i=0;i<60;i++)r.push([gun(2026,1+Math.floor(i/10),1+i%28),['A','B'][i%2],101+Math.floor(rnd()*300)]);XL.utils.book_append_sheet(wb,XL.utils.aoa_to_sheet(r),ad)});
const fUc=path.join(D,'uc_sayfa.xlsx');XL.writeFile(wb,fUc);
(async()=>{const b=await chromium.launch(),ctx=await b.newContext({locale:'tr-TR'});const errs=[];
 const ac=async f=>{const p=await ctx.newPage();p.on('pageerror',e=>errs.push(e.message));await p.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));await p.setInputFiles('#file',f);await p.waitForSelector('#ozetPanel .oz-card');return p};
 const oteki=async p=>{await p.click('#ozetPanel .oz-safe .oz-safebtn .btn:last-child');await p.waitForSelector('#ozetPanel .oz-ask')};
 const gor=p=>p.evaluate(()=>({guv:!!document.querySelector('#ozetPanel .oz-safe'),serit:(document.querySelector('#ozetPanel .oz-safe')||{}).innerText||'',sor:!!document.querySelector('#ozetPanel .oz-ask'),kart:document.querySelectorAll('#ozetPanel .oz-card').length,onay:!!document.querySelector('#ozetPanel .oz-confirm'),cumle:(document.querySelector('#ozetPanel .oz-lead')||{}).innerText||'',ilk:(document.querySelector('#ozetPanel .oz-card')||{}).innerText||'',soru:(document.querySelector('#ozetPanel .oz-ask')||{}).innerText||''}));
 let p=await ac(fOda),x=await gor(p);
 ok(x.guv&&!x.sor&&x.kart>0&&/Kayıt sayısı/.test(x.cumle)&&!/Oda/.test(x.cumle)&&/numara da olabilir/.test(x.serit)&&/Oda toplamı/.test(x.serit),'oda numarası: özet kayıt sayısıyla açılıyor, Oda toplanmıyor, aday üstte duruyor',x);
 ok(!/Oda/.test(await p.$$eval('#ozetPanel .oz-card',e=>e.map(c=>c.innerText).join(' | '))),'güvenli açılışta Oda yan kartta da toplanmıyor');
 await oteki(p);x=await gor(p);ok(x.sor&&x.kart===0&&/Oda/.test(x.soru),'"Öteki seçenekler" adayları, önizlemeleri ve örnek satırları açıyor',x);
 const pv=await p.$$eval('#ozetPanel .oz-askpv',e=>e.map(x=>x.innerText));
 ok(pv.length===2&&/Oda [\d.,]+ ?(bin|Mn)?/.test(pv[0])&&/Kayıt sayısı/.test(pv[1]),'her adayın yanında özetin nasıl başlayacağı yazıyor (önizleme)',pv);
 ok(await p.evaluate(()=>!('main' in OZ.ov)),'önizleme seçimi kalıcı yapmıyor');
 const smp=await p.evaluate(()=>({satir:document.querySelectorAll('#ozetPanel .oz-asktbl tbody tr').length,bas:[...document.querySelectorAll('#ozetPanel .oz-asktbl th')].map(x=>x.innerText),koyu:[...document.querySelectorAll('#ozetPanel .oz-asktbl th.oz-askc')].map(x=>x.innerText)}));
 ok(smp.satir===3&&smp.koyu.join()==='Oda'&&smp.bas.includes('Poliklinik'),'dosyadan üç satır gösteriliyor, aday sütun vurgulu',smp);
 await p.click('#ozetPanel .oz-askrow:last-child .btn');await p.waitForSelector('#ozetPanel .oz-card');x=await gor(p);
 ok(!x.sor&&/Kayıt sayısı/.test(x.cumle)&&!/Oda/.test(x.cumle),'"Kayıtları say" seçilince özet kayıt sayısıyla kuruluyor',x.cumle);
 ok(!/Oda/.test(await p.$$eval('#ozetPanel .oz-card',e=>e.map(c=>c.innerText).join(' | '))),'"Kayıtları say" denince Oda yan kartta da toplanmıyor');await p.close();
 p=await ac(fOda);x=await gor(p);ok(!x.sor&&x.kart>0,'aynı yapıdaki dosya yeniden açılınca seçim hatırlanıyor, yeniden sorulmuyor',x);
 await p.click('#ozetPanel .oz-chosen .btn');await p.waitForSelector('#ozetPanel .oz-ask');x=await gor(p);ok(x.sor&&x.kart===0,'"Başka sayı seç" adayları ve önizlemeleri geri getiriyor',x);await p.close();
 p=await ac(fSat);x=await gor(p);ok(!x.sor&&x.kart>0&&x.onay&&/Tutar/.test(x.cumle),'satış: özet kuruluyor ve "doğru mu?" satırı var',x);
 await p.click('#ozetPanel .oz-confirm .btn');await p.waitForSelector('#ozetPanel .oz-chosen');x=await gor(p);const sec=await p.textContent('#ozetPanel .oz-chosen');ok(/senin seçimin: Tutar toplamı/.test(sec)&&x.kart>0,'"Evet, doğru" denince soru kalkıyor, seçim yazıyor, özet duruyor',sec);await p.close();
 p=await ac(fAz);x=await gor(p);if(x.guv){await p.click('#ozetPanel .oz-safe .oz-safec');await p.waitForSelector('#ozetPanel .oz-chosen');x=await gor(p)}
 ok(/karşılaştırma için az/.test(x.cumle)&&!/[▲▼]/.test(x.ilk)&&!/yüksek|düşük/.test(x.cumle),'6 günde 14 dağınık satır: dönem kıyası kurulmuyor, nedeni yazıyor',x);await p.close();
 p=await ac(fOy);x=await gor(p);ok(/olağan oynaması içinde/.test(x.cumle)&&/%4/.test(x.cumle),'oynak seride küçük değişim: yüzde yazıyor, "olağan oynama içinde" notuyla',x.cumle);await p.close();
 p=await ac(fBu);x=await gor(p);ok(!/olağan oynaması/.test(x.cumle)&&/%5 yüksek/.test(x.cumle),'her ay %5 büyüyen seri oynak sayılmıyor',x.cumle);await p.close();
 p=await ac(fCok);x=await gor(p);const cip=await p.$$eval('#ozetPanel .oz-safe .oz-safec',e=>e.length);
 ok(x.guv&&cip===3&&!(await p.evaluate(()=>document.documentElement.scrollWidth>window.innerWidth)),'çok adayda üstte en çok üç aday var, sayfa taşmıyor',[x.guv,cip]);await oteki(p);const kal=await p.evaluate(()=>({acik:[...document.querySelectorAll('#ozetPanel .oz-ask > .oz-askrow')].length,gizli:document.querySelectorAll('#ozetPanel .oz-askmore .oz-askrow').length,kapali:!document.querySelector('#ozetPanel .oz-askmore').open,sut:document.querySelectorAll('#ozetPanel .oz-asktbl th').length,tasma:document.documentElement.scrollWidth>window.innerWidth}));
 ok(kal.acik===3&&kal.gizli===3&&kal.kapali&&kal.sut<=6&&!kal.tasma,'çok adayda ilk ikisi ve "Hiçbiri" açık, gerisi "Öteki adaylar" altında kapalı',kal);await p.close();
 p=await ac(fG1);x=await gor(p);ok(x.guv,'Giriş: ilk tabloda özet kayıt sayısıyla açılıyor, aday üstte',x);await p.click('#ozetPanel .oz-safe .oz-safec');await p.waitForSelector('#ozetPanel .oz-chosen');await p.close();
 p=await ac(fG2);x=await gor(p);const bil=await p.evaluate(()=>({ana:OZ.lastR.main&&OZ.lastR.main.name,not:(document.querySelector('#ozetPanel .oz-known')||{}).innerText||''}));
 ok(!x.sor&&x.kart>0&&bil.ana==='Giriş'&&/daha önce böyle seçmiştin/.test(bil.not),'farklı yapıdaki ikinci tabloda aynı adlı sütun yeniden sorulmuyor, nedeni yazıyor',bil);
 await p.click('#ozetPanel .oz-known .btn:last-child');await p.waitForSelector('#ozetPanel .oz-safe');ok(true,'"Hatırlananları unut" denince adaylar yeniden üstte');await p.close();
 p=await ctx.newPage();await p.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));await p.setInputFiles('#file',fUc);await p.waitForSelector('#sheetPick');
 await p.evaluate(()=>[...document.querySelectorAll('#sheetPick button')].find(b=>/Tümünü seç|Select all/.test(b.innerText)).click());await p.click('#sheetPick .btn.main');await p.waitForSelector('#ozetPanel .oz-card');
 const pano=await p.evaluate(()=>{const s=[...document.querySelectorAll('select')].find(e=>e.getAttribute('aria-label')==='Gösterilen pano');return s?[...s.options].map(o=>o.text):[]});
 ok(pano.length===3&&/^Randevu · A$/.test(pano[0])&&/^Dolaplar · B$/.test(pano[1])&&/^Raflar · C$/.test(pano[2]),'pano adı sayfa adından geliyor',pano);await p.close();
 /* Uzak düşen tarih: 600 satır 2026, dört satır 2062 yazılmış; son dönem o dört satır olmamalı */
 {const u=[];for(let i=0;i<600;i++)u.push(`${gun(2026,1+Math.floor(i/50),1+i%28)};${['A','B'][i%2]};${para(100+rnd()*400)}`);for(let i=0;i<4;i++)u.push(`${gun(2062,3,1+i)};A;${para(250)}`);
  p=await ac(yaz('uzak.csv','Tarih;Bölge;Tutar',u));x=await gor(p);const nt=await p.evaluate(()=>(STATE.notes||[]).filter(n=>n.stray).map(n=>n.t).join(' '));
  ok(/Ara 2026/.test(x.cumle)&&!/2062/.test(x.cumle)&&/4 satırın tarihi/.test(nt)&&/2062/.test(nt),'dört satırı 2062 yazılmış dosyada son dönem Aralık 2026, uzak tarihler söyleniyor',[x.cumle,nt]);await p.close()}
 /* Yıl sütunu dönemdir: ülke × yıl tablosunda yıllar üst üste toplanmaz */
 {const y=[];for(const ul of ['A','B','C','D'])for(let k=0;k<12;k++)y.push(`${ul};${2010+k};${para(1000+k*50+rnd()*20)}`);
  p=await ac(yaz('yil.csv','Ülke;Yıl;Tutar',y));x=await gor(p);ok(/^2021/.test(x.cumle.trim())&&/önceki yıla göre/.test(x.cumle),'yıl sütunu dönem: son yıl önceki yılla karşılaştırılıyor',x.cumle);await p.close()}
 /* Koordinat ve birikimli: boylam toplanmaz; her şubede hiç azalmayan sayı ana sayı olmaz */
 {const k=[];let top={A:0,B:0};for(let i=0;i<400;i++){const s=['A','B'][i%2],ad=1+Math.floor(rnd()*9);top[s]+=ad;k.push(`${gun(2026,1+Math.floor(i/40),1+i%28)};${s};${(41+rnd()).toFixed(5).replace('.',',')};${(-(29+rnd())).toFixed(5).replace('.',',')};${ad};${top[s]}`)}
  p=await ac(yaz('koor.csv','Tarih;Şube;Lat;Lon;Adet;Sayaç',k));const r=await p.evaluate(()=>{const m=ozModel(),R=m.R,c=n=>STATE.byName.get(n);return {ana:R.main&&R.main.name,geo:[c('Lat').geo,c('Lon').geo],cum:c('Sayaç').cum,kart:m.cards.map(q=>q.l)}});
  ok(r.ana==='Adet'&&r.geo[0]&&r.geo[1]&&r.cum&&!r.kart.some(l=>/^(Lat|Lon)/.test(l)),'enlem ve boylam kartlara girmiyor, sayaç birikimli sayılıyor, ana sayı Adet',r);await p.close()}
 /* Pareto en büyük 20 değeri çizer: kesildiği ve dışarıda kalan pay yazılır; %80 sınırı kesilen listeden değil bütün değerlerden bulunur (1 Ocak 2027) */
 {const sat=[],top={};for(let k=0;k<37;k++)for(let i=0;i<3;i++){const t=1000+k*10+i;sat.push(`Ü${k};${t}`);top['Ü'+k]=(top['Ü'+k]||0)+t}
  const v=Object.values(top).sort((a,b)=>b-a),hep=v.reduce((a,b)=>a+b,0);let n=0,t=0;while(t/hep<.8)t+=v[n++];const kalan=v.slice(20).reduce((a,b)=>a+b,0)/hep*100;
  const f=yaz('pareto.csv','Ürün;Tutar',sat),g=yaz('pareto20.csv','Ürün;Tutar',sat.slice(0,60));
  const par=p=>p.evaluate(()=>{const b=buildChart(mkSpec({type:'k2',k:'pareto',x:'Ürün',y:'Tutar',agg:'sum'}),computeMask(null),'t');return {f:b.finding||'',n:b.table.rows.length}});
  p=await ac(f);let r=await par(p);ok(r.n===20&&r.f.includes(`İlk ${n} değer`)&&r.f.includes('17 değer daha var')&&r.f.includes('%'+kalan.toFixed(2).replace('.',',').replace(/0$/,'')),'Pareto: 37 değerin 20\'si çizildiğini, kalanın payını ve doğru %80 sınırını yazıyor',[r,n,kalan]);
  await p.evaluate(()=>{LANG='en'});r=await par(p);ok(/17 more hold/.test(r.f),'Pareto notu İngilizcede de var',r);await p.close();
  p=await ac(g);r=await par(p);ok(r.n===20&&!/daha var/.test(r.f),'tam 20 değerde kesilme notu yok',r);await p.close()}
 /* Yılsız ay adları: kasımda başlayıp ocağa geçen dosyada takvim sırası zaman sırası değildir, söylenir */
 for(const [ad,ay,not] of [['kasimdan',['Kasım','Aralık','Ocak','Şubat'],true],['tersten',['Şub','Oca','Ara','Kas'],true],['ocaktan',['Ocak','Şubat','Kasım','Aralık'],false],['yilicitersten',['Aralık','Kasım','Şubat','Ocak'],false],['karisik',['Mart','Ocak','Kasım','Nisan','Şubat'],false]]){
  p=await ac(yaz('ay_'+ad+'.csv','Ay;Bölge;Tutar',ay.flatMap((m,i)=>['A','B','C'].map((b,k)=>`${m};${b};${100+i*10+k}`))));
  const r=await p.evaluate(()=>({not:(STATE.notes||[]).some(n=>/yıl yok/.test(n.t)),graf:/yıl yok/.test(buildChart(mkSpec({type:'bar',x:'Ay',y:'Tutar',agg:'sum'}),computeMask(null),'t').finding)}));
  ok(r.not===not&&r.graf===not,'yılsız ay adları ('+ad+'): takvim sırası '+(not?'söyleniyor':'için not yok'),r);await p.close()}
 ok(!errs.length,'sayfa hatası yok',errs);
 await b.close();fs.rmSync(D,{recursive:true,force:true});console.log(hata?hata+' HATA':'TAMAM');process.exit(hata?1:0)})();
