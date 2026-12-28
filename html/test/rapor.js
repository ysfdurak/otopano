/* Rapor biçimindeki tablolar: iki satır başlık, birleştirilmiş hücre, yan yana dönemler, süreler, toplanmayan ölçüler;
   yapıştırma, başlık/yorum, metin kopyalama; TR = EN sayıları. Beklenen sayılar openpyxl ile dosyadan hesaplanmıştır (rapor_beklenen.py). */
const {chromium}=require('playwright');const path=require('path');const {execFileSync}=require('child_process');
const D=path.join(__dirname,'rapor'),URL='file://'+path.join(__dirname,'..','dist','Otopano.html');
const B=JSON.parse(execFileSync('python3',[path.join(__dirname,'rapor_beklenen.py')]));
let bad=0;const ok=(c,t,x)=>{if(!c)bad++;console.log((c?'ok   ':'HATA ')+t+(c||x===undefined?'':' → '+JSON.stringify(x)))};
const near=(a,b)=>Math.abs(a-b)<=Math.abs(b)*1e-9+1e-6;
(async()=>{
 const b=await chromium.launch();const errs=[];
 /* Program emin değilse ana sayıyı sorar (25 Aralık 2026); test programın tahminini onaylar */
 /* Program emin değilse özet kayıt sayısıyla açılır ve adaylar üstte durur: programın ilk adayı seçilir */
const sor=async p=>{await p.waitForSelector('#ozetPanel .oz-card');if(await p.$('#ozetPanel .oz-safe')){await p.click('#ozetPanel .oz-safe .oz-safec');await p.waitForSelector('#ozetPanel .oz-chosen')}};
 const open=async(f,loc='tr-TR')=>{const p=await (await b.newContext({locale:loc,viewport:{width:1280,height:800},permissions:['clipboard-read','clipboard-write']})).newPage();
  p.on('pageerror',e=>errs.push(e.message));p.on('console',m=>m.type()==='error'&&errs.push(m.text()));await p.goto(URL);
  if(f){await p.setInputFiles('#file',path.join(D,f));await sor(p)}return p};
 const sum=(p,n)=>p.evaluate(n=>STATE.byName.get(n).values.reduce((a,x)=>a+(x||0),0),n);
 const head=p=>p.evaluate(()=>{const m=ozModel();return {v:m.headV,period:m.period,cards:m.cards.map(c=>c.l+'|'+c.v),alerts:m.alerts.map(a=>a.k+': '+a.t),n:STATE.N,cols:STATE.columns.map(c=>c.name+':'+c.type),ch:(m.cards[0].d||[])[1],R:{main:m.R.main&&m.R.main.name,agg:m.R.agg,target:m.R.target&&m.R.target.name}}});
 let p=await open('genis_aylar.xlsx'),h=await head(p);
 ok(h.period==='Eki 2026','aylar yan yana: son dönem Eki 2026',h.period);
 ok(near(h.v,B.genis.ekim),'Ekim toplamı dosyayla aynı',[h.v,B.genis.ekim]);
 ok(near(await sum(p,'Satış'),B.genis.toplam),'Toplam sütunu ve Genel Toplam satırı iki kez sayılmıyor');
 ok(await p.evaluate(()=>STATE.notes.some(n=>/alınmayan sütunlar: Toplam/.test(n.t))),'alınmayan sütun bildiriliyor');
 await p.evaluate(()=>setMode('check'));await p.getByLabel(/Yan yana duran/).uncheck();
 ok(await p.evaluate(()=>STATE.byName.has('Ocak')&&STATE.N===16),'satıra çevirme kapatılınca ilk hâli geliyor');
 await p.getByLabel(/Yan yana duran/).check();ok(await p.evaluate(()=>STATE.byName.has('Dönem')&&STATE.N===160),'yeniden açılınca satırlar geliyor');
 /* çıktı */
 await p.evaluate(()=>setMode('ozet'));await p.click('.oz-edit');await p.fill('#ozTitleInp','Ekim satış özeti');await p.fill('#ozNoteInp','Akdeniz izlenecek.');await p.click('.oz-meta .btn.main');
 ok(await p.textContent('.oz-title')==='Ekim satış özeti'&&await p.textContent('.oz-note')==='Akdeniz izlenecek.','başlık ve yorum görünüyor');
 await p.click('.oz-copy');const cp=await p.evaluate(()=>navigator.clipboard.readText());
 ok(cp.startsWith('Ekim satış özeti')&&cp.includes('Akdeniz izlenecek.')&&cp.includes('Dikkat edilecekler')&&cp.includes('Kaynak: genis_aylar.xlsx'),'kopyalanan metin eksiksiz',cp.slice(0,200));
 ok(await p.evaluate(()=>{const k=ozPrintClone();return k.textContent.includes('Ekim satış özeti')&&k.textContent.includes('Akdeniz izlenecek.')}),'PDF ve görselde başlık ve yorum var');
 ok(await p.evaluate(()=>{const x=ozxBuild();return JSON.stringify([...(x.W||x.cells||new Map()).values?(x.W||x.cells).values():[]]).includes('Akdeniz izlenecek.')||JSON.stringify(x).includes('Akdeniz izlenecek.')}).catch(()=>false),'Excel çıktısında yorum var');
 p=await open('iki_baslik.xlsx');h=await head(p);
 ok(near(h.v,B.iki.son),'iki satır başlık + birleşik hücre: Aralık 2026 toplamı',[h.v,B.iki.son]);
 ok(near(await p.evaluate(()=>{const m=ozModel();return m.breaks.find(b=>b.col.name==='Depo').rows.find(r=>r.k==='İzmir').v}),B.iki.izmir),'İzmir üç vardiyanın toplamı');
 ok(h.cols.join()==='Depo:category,Vardiya:category,Dönem:date,Değer:number','sütunlar doğru',h.cols);
 ok(await p.evaluate(()=>ozModel().trend.rows.every(r=>r.v>0)),'raporda olmayan aylar sıfır çizilmiyor');
 p=await open('plan_fiili.xlsx');h=await head(p);
 ok(h.cols.includes('Plan:number')&&h.cols.includes('Fiili:number'),'ay altında Plan/Fiili iki ölçü olur',h.cols);
 ok(near(await sum(p,'Fiili'),B.plan.fiili),'alt toplam satırları (Depo Toplamı) sayılmıyor',[await sum(p,'Fiili'),B.plan.fiili]);
 ok(h.R.target==='Plan'&&h.R.main==='Fiili','Plan sütunu hedef olarak okunuyor',h.R);
 p=await open('proje.xlsx');h=await head(p);ok(near(await p.evaluate(()=>ozModel().cards.find(c=>/30 gün/.test(c.l)).rows.reduce((a,x)=>a+x,0)),B.proje.yakin),'biten projeler gecikmiş sayılmıyor',h);
 p=await open('yillar.xlsx');h=await head(p);
 ok(h.period==='2026'&&near(h.v,B.yil.son)&&/önceki yıla/i.test(await p.textContent('.oz-lead')),'yıl sütunları yıllık okunuyor',h);
 p=await open('ustbilgili.xlsx');h=await head(p);
 ok(h.cols.includes('Personel:category')&&h.R.main==='Toplanan','üst bilgi satırı başlığa karışmıyor, ana ölçü miktar',h);
 ok(h.cols.includes('Süre (dk):number')&&near(await sum(p,'Süre (dk)'),B.ust.sure),'saat biçimli süre dakika oluyor');
 p=await open('personel.xlsx');h=await head(p);
 ok(h.cards.some(c=>/^Performans Puanı\|/.test(c))&&h.cards.some(c=>c==='Yaş|'+B.per.yas),'yaş ve puan toplanmıyor, ortalaması alınıyor',h.cards);
 /* yapıştırma */
 p=await open();await p.evaluate(()=>navigator.clipboard.writeText('Tarih\tŞube\tCiro\n01.01.2026\tA\t1.000,50\n01.02.2026\tA\t2.000\n01.03.2026\tB\t3.000\n01.03.2026\tA\t500'));
 await p.click('#pasteBtn');await p.keyboard.press('Control+V');await p.waitForSelector('#ozetPanel .oz-card');
 ok(near(await sum(p,'Ciro'),6500.5),'Excel\'den yapıştırılan tablo okunuyor');
 p=await open();await p.click('#pasteBtn');await p.fill('#pasteArea','merhaba');await p.click('#pasteGo');ok(await p.isVisible('#error'),'tablo olmayan metinde uyarı');
 /* örnekler ve hedefler, telefon */
 for(const s of ['sample','sampleWide','sampleStock']){p=await open();await p.setViewportSize({width:390,height:844});await p.click('#'+s);await p.waitForSelector('#ozetPanel .oz-card');ok(await p.evaluate(()=>document.documentElement.scrollWidth<=390),s+' açılıyor, telefonda taşma yok')}
 p=await open();const [fc]=await Promise.all([p.waitForEvent('filechooser'),p.click('[data-goal=match]')]);await fc.setFiles(path.join(D,'personel.xlsx'));await p.waitForSelector('#matchPanel:not([hidden])');ok(true,'"Eşleşmeyenleri bul" doğru ekrana götürüyor');
 /* TR = EN sayıları ve İngilizce ekranda Türkçe kalmaması */
 for(const f of ['genis_aylar.xlsx','iki_baslik.xlsx','personel.xlsx']){const a=await head(await open(f)),q=await open(f,'en-GB'),e=await head(q);ok(near(a.v,e.v)&&a.n===e.n,'TR = EN: '+f);
  const t=await q.evaluate(()=>{const u=new Set();STATE.columns.forEach(c=>{u.add(c.name);if(c.type!=='number'&&c.type!=='date')c.values.forEach(v=>v&&u.add(String(v)))});let s=document.querySelector('#main').innerText+' '+document.querySelector('#rail').innerText;[...u].sort((a,b)=>b.length-a.length).forEach(x=>{s=s.split(x).join('')});return (s.match(/[^\s]*[çğışöüÇĞİŞÖÜ][^\s]*/g)||[]).filter(x=>!/₺/.test(x))});ok(t.length===0,'İngilizce ekranda Türkçe yok: '+f,t.slice(0,8))}
 p=await open(null,'en-GB');ok(await p.evaluate(()=>!/[çğışöüÇĞİŞÖÜ]/.test(document.querySelector('#start').innerText)),'İngilizce giriş ekranı',await p.evaluate(()=>(document.querySelector('#start').innerText.match(/.*[çğışöüÇĞİŞÖÜ].*/g))));
 ok(!errs.length,'konsol hatası yok',errs);
 await b.close();console.log(bad?bad+' HATA':'TAMAM');process.exit(bad?1:0)})();
