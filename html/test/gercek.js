/* Gerçek dosyalarda (Enron iş kitapları, BDDK, TBB Risk Merkezi, ABD Hazinesi, IIE, Defra, Nijerya hazinesi) görülen düzenlerin sentetik karşılıkları.
   Beklenen sayılar burada elle/üreten koddan gelir. */
const {chromium}=require('playwright');const path=require('path');
(async()=>{const b=await chromium.launch(),p=await b.newPage({locale:'tr-TR'});await p.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));
const r=await p.evaluate(()=>{let s=77;const rnd=()=>{s=(s*1664525+1013904223)>>>0;return s/4294967296},ri=(a,b)=>a+Math.floor(rnd()*(b-a+1));
 const sh=rows=>{const c=rows.map(x=>x.slice());c.forEach((x,i)=>x.no=i+1);return shapeTable(c,{})};
 const col=(t,n)=>{const c=t.names.findIndex(x=>x===n);return t.data.reduce((a,x)=>a+(typeof x[c]==='number'?x[c]:0),0)};
 const o={};let t;
 /* 1. Sağdaki notta "total" geçen satır toplam değildir */
 t=sh([['Hesap','Kalem','Tutar','Not'],['A','x',100,null],['A','y',250,'total of June'],['B','z',300,null],['Toplam',null,650,null]]);o.not=[t.audit.ok,t.audit.bad.length,t.data.length>=3&&col({...t,data:t.data.filter(x=>x[0]!=='Toplam')},'Tutar')];
 /* 2. Bölge satırı altındaki illerin toplamı; yanında plaka kodu */
 const B={'Batı Marmara':[['Edirne',120,40],['Tekirdağ',310,75]],'Ege':[['İzmir',900,410],['Aydın',205,66],['Muğla',180,91]],'Akdeniz':[['Antalya',640,220],['Mersin',330,175]]};
 const R=[['Kod','İller','Kredi','Mevduat'],[34,'İstanbul',5000,2100]];let k=1,sm=5000;for(const g in B){R.push([g,g,B[g].reduce((a,x)=>a+x[1],0),B[g].reduce((a,x)=>a+x[2],0)]);B[g].forEach(x=>{R.push([k++,...x]);sm+=x[1]})}
 R.push([null,'Toplam',sm,2100+40+75+410+66+91+220+175]);t=sh(R);const leaf=t.data.filter(x=>!x.includes('Toplam'));o.ust=[t.names[0],col({...t,data:leaf},'Kredi'),sm,leaf.length,t.audit&&t.audit.bad.length,[...new Set(leaf.map(x=>x[0]))].join()];
 /* 3. Adı "Toplam Ana Hat" olan bölüm toplamı ilk satırı atlamış */
 t=sh([['Kalem','Maliyet'],['Boru',29660],['İstasyon 1',26523],['İstasyon 2',26735],['İstasyon 3',26000],['Toplam Ana Hat',79258],[],['Sayaç',3150],['Vana',1200],['Toplam Bağlantı',4350]]);o.atla=[t.audit.bad.map(x=>[x.no,x.said,x.calc]),t.data.length];
 /* 3b. Aynı düzende "Toplam Alan" gerçek bir kalem adı olabilir: uyarı yok, satır veride kalır */
 t=sh([['Gösterge','Değer'],['Toplam Alan',5210],['Ekili Alan',1804],['Nüfus',9921],['Toplam Hane',411]]);o.kalem=[t.audit?t.audit.bad.length:0,t.data.length];
 /* 4. Rapor ölçütü satırları başlık değildir */
 t=sh([['Payment Report'],['Created Date:',null,null,'-',null],['Finalized Date:',null,'2019-06-11','-','2019-06-11'],['Amount:',null,'-',null,null],['No','Payer','Beneficiary','Amount','Description'],[1,'A','X',500,'d'],[2,'B','Y',700,'e'],[3,'A','Z',900,'f']]);o.olcut=t.names;
 /* 5. İlk hücresi boş yıl başlığı, 1990 öncesi */
 t=sh([['Tarım sayımı'],[null,1900,1910,1920,1930,1940],['Buğday',706.5,694.1,738.2,536.5,673.9],['Arpa',665.7,586.6,622.4,396,479.2]]);o.yil=[t.names,t.data.length];
 /* 6. Girintili adlar, notlar bölümü, toplamın dökümü */
 const Y=[2024,2025,2026];t=sh([['Gelir tahmini'],[null,null,null,...Y],['VERGİ'],[null,'Kurumlar',null,1000,1100,1200],[null,'Muafiyet:'],[null,null,'Kaldırılsın',300,310,320],[null,null,'Ar-Ge desteği',-300,-310,-320],[null,'Asgari vergi',null,50,60,70],[null,null,'Ara toplam, Vergi',1050,1160,1270],[],['HARÇ'],[null,'Pasaport',null,20,21,22],[null,'Tapu',null,30,31,32],[null,null,'Ara toplam, Harç',50,52,54],[],['TOPLAM, BÜTÇE',null,null,1100,1212,1324],['Toplam, gelir etkisi',null,null,1500,1600,1700],['Toplam, gider etkisi',null,null,-400,-388,-376],['NOTLAR:'],['Asgari vergi',null,null,9,9,9]]);
 {const v=t.names.findIndex(x=>typeof t.data[0][t.names.indexOf(x)]==='number'),d=t.names.findIndex((x,c)=>/2026/.test(String(t.data[2]&&t.data[2][c])));o.girinti=[t.names[0],t.data.filter(x=>x.some(y=>/^2026/.test(String(y)))).reduce((a,x)=>a+x[v],0),t.audit.bad.length]}
 /* 7. Öğretim yılı, dipnot numarası yapışmış */
 {const c=buildColumn('Yıl',0,[['2018/19'],['2019/20'],['2020/214'],['2021/22'],['2022/23']],{',':0,'.':0});o.ogretim=c.type}
 /* 8. Adında toplam yazmayan bölüm toplamı */
 t=sh([['Firma','Tür','Miktar'],['A','Giriş',5200],['B','Giriş',3100],['Nakit giriş',null,8300],[],['C','Çıkış',-900],['D','Çıkış',-1700],['Nakit çıkış',null,-2600],[],['Genel Toplam',null,5700]]);o.gizli=[t.audit.bad.length,col({...t,data:t.data.filter(x=>x[0]!=='Genel Toplam')},'Miktar')];
 /* 9. Üst satır arama: düz tablolarda hiç çalışmaz, hiyerarşik tabloda doğru toplamı verir */
 let yanlis=0,kacan=0;for(let i=0;i<500;i++){const n=ri(6,60),nc=ri(1,3),d=Array.from({length:n},(_,q)=>['K'+q,...Array.from({length:nc},()=>ri(0,i%2?50:9000))]);if(findParents(['Ad',...Array(nc).fill('Tutar').map((x,q)=>x+q)],d,d.map(()=>false),d.map(()=>false)))yanlis++}
 for(let i=0;i<300;i++){const d=[];let top=0;for(let g=ri(2,8);g>0;g--){const ch=Array.from({length:ri(2,9)},(_,q)=>['İl'+g+q,ri(1,9000),ri(1,900)]);d.push(['Bölge'+g,ch.reduce((a,x)=>a+x[1],0),ch.reduce((a,x)=>a+x[2],0)],...ch);top+=ch.reduce((a,x)=>a+x[1],0)}
  const h=findParents(['Ad','Tutar','Ücret'],d,d.map(()=>false),d.map(()=>false));if(!h||d.reduce((a,x,q)=>a+(h.parent.has(q)?0:x[1]),0)!==top)kacan++}
 o.fuzz=[yanlis,kacan];
 return o});
let bad=0;const ok=(c,t,x)=>{if(!c)bad++;console.log((c?'ok   ':'HATA ')+t+(c?'':' → '+JSON.stringify(x)))};const eq=(a,b)=>JSON.stringify(a)===JSON.stringify(b);
ok(eq(r.not,[1,0,650]),'sağdaki notta "total" geçen satır veride kalır',r.not);
ok(r.ust[0]==='Grup'&&r.ust[1]===r.ust[2]&&r.ust[3]===8&&!r.ust[4]&&/Batı Marmara,Ege,Akdeniz/.test(r.ust[5]),'bölge satırları iki kez sayılmıyor',r.ust);
ok(eq(r.atla,[[[6,79258,108918]],6]),'bölüm toplamının atladığı ilk satır bulunuyor',r.atla);
ok(eq(r.kalem,[0,4]),'"Toplam Alan" adlı kalem veride kalıyor',r.kalem);
ok(eq(r.olcut,['No','Payer','Beneficiary','Amount','Description']),'ölçüt satırları başlık sanılmıyor',r.olcut);
ok(r.yil[0].length===3&&r.yil[1]===10,'ilk hücresi boş yıl başlığı satırlara çevriliyor',r.yil);
ok(eq(r.girinti,['Kalem',1324,0]),'girintili adlar, notlar ve toplam dökümü doğru',r.girinti);
ok(r.ogretim==='date','öğretim yılı tarih olarak okunuyor',r.ogretim);
ok(eq(r.gizli,[0,5700]),'adında toplam yazmayan bölüm toplamı sayılmıyor',r.gizli);
ok(r.fuzz[0]<=2&&r.fuzz[1]===0,'üst satır arama: 500 düz tabloda '+r.fuzz[0]+' yanlış, 300 hiyerarşide '+r.fuzz[1]+' kaçan',r.fuzz);
/* Dosyadan özete kadar */
const fs=require('fs'),D=path.join(__dirname,'gercek'),B=JSON.parse(fs.readFileSync(path.join(D,'beklenen.json')));
/* Program emin değilse özet kayıt sayısıyla açılır ve adaylar üstte durur: programın ilk adayı seçilir */
const sor=async p=>{await p.waitForSelector('#ozetPanel .oz-card');if(await p.$('#ozetPanel .oz-safe')){await p.click('#ozetPanel .oz-safe .oz-safec');await p.waitForSelector('#ozetPanel .oz-chosen')}};
const ac=async f=>{const q=await b.newPage({locale:'tr-TR'});await q.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));await q.setInputFiles('#file',path.join(D,f));await sor(q);
 const x=await q.evaluate(()=>({kind:ozModel().kind,bad:STATE.audit?STATE.audit.bad.map(b=>[b.no,b.why]):[],metin:document.querySelector('#ozetPanel').innerText,top:Object.fromEntries(STATE.columns.filter(c=>c.type==='number').map(c=>[c.name,c.values.reduce((a,v)=>a+(v||0),0)])),n:STATE.N,bos:[...document.querySelectorAll('.oz-svg text')].some(t=>t.textContent==='null')}));await q.close();return x};
let x=await ac('bolge_iller.xlsx');ok(x.top['Özel']===B.bolge.ozel&&x.n===B.bolge.il&&/Batı Yaka/.test(x.metin),'dosya: il toplamları, bölge kırılımı',x.top);
x=await ac('bolum_toplami.xlsx');ok(x.top.Maliyet===B.bolum.toplam&&x.bad.length===2&&/2\. satır/.test(x.bad[0][1])&&x.bad[1][0]===12,'dosya: atlanan satır ve taşınan hata',x.bad);
x=await ac('yan_not.xlsx');ok(x.top.Tutar===B.not.toplam,'dosya: nottaki total',x.top);
x=await ac('son_ay_bos.xlsx');ok(/Tem 2026: Miktar/.test(x.metin),'dosya: değeri olmayan son ay atlanır',x.metin.slice(0,300));
x=await ac('siralama.xlsx');ok(x.kind!=='stok'&&!/altında/.test(x.metin),'dosya: sıralama listesi stok değil',x.kind);
x=await ac('olcut_satirlari.xlsx');ok(x.top.Amount===B.olcut.toplam,'dosya: ölçüt satırları',x.top);
x=await ac('abd_aylik.xlsx');ok(/Eki 2026/.test(x.metin)&&x.top.Sales===B.abd.toplam,'dosya: ABD aylık listesi ay/gün okunuyor',x.metin.slice(0,200));
x=await ac('satis_fatura.xlsx');ok(x.kind!=='stok'&&Math.abs(x.top.Amount-B.fatura.toplam)<.01,'dosya: fatura satırları durum listesi sanılmıyor',[x.kind,x.top]);
x=await ac('stok_saatli.xlsx');ok(x.kind==='stok'&&x.metin.replace(/[.\s]/g,'').includes(String(B.saatli.deger)),'dosya: saatli sayımda son günün bütün satırları',[x.kind,B.saatli,x.metin.slice(0,300)]);
x=await ac('basliksiz.xlsx');ok(x.n===B.basliksiz.n&&Object.values(x.top).includes(B.basliksiz.toplam),'dosya: başlıksız listede ilk satır da sayılır',[x.n,x.top]);
x=await ac('hata_hucresi.xlsx');ok(x.top.Tutar===B.hata.toplam&&/2 hücre hata veriyor \(#YOK\).*Satır: 6, 11/.test(x.metin),'dosya: hata hücresi özette söylenir',[x.top,x.metin.slice(0,400)]);
x=await ac('girintili.xlsx');ok(Object.values(x.top).length===1&&/Asgari ücret istisnası/.test(x.metin)&&x.metin.includes('26,1'),'dosya: girintili adlar (eklentiyle aynı dosya)',x.top);
x=await ac('ogretim_yili.xlsx');ok(x.metin.replace(/[.\s]/g,'').includes(String(B.ogretim.son)),'dosya: öğretim yılı',x.metin.slice(0,200));
x=await ac('gostergeler.xlsx');ok(/ayrı bir gösterge/.test(x.metin)&&x.metin.includes('93,9'),'dosya: gösterge tablosu',x.metin.slice(0,300));
x=await ac('sureler.xlsx');ok(x.top['Mesai (dk)']>B.sure.mesai_ekim&&'Duruş süresi (dk)' in x.top&&!('Başlangıç saati' in x.top),'dosya: süreler dakikaya çevriliyor',x.top);
x=await ac('sureler_saat.xlsx');ok('Mesai (dk)' in x.top&&!('Başlangıç saati' in x.top),'dosya: saat biçimli başlangıç saati toplanmıyor',x.top);
const rol=async f=>{const q=await b.newPage({locale:'tr-TR'});await q.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));await q.setInputFiles('#file',path.join(D,f));await sor(q);
 const x=await q.evaluate(()=>{const R=ozRoles();return {tur:R.profile,tarih:R.date&&R.date.name,ana:R.main&&R.main.name,agg:R.agg,ek:R.extra.map(e=>e.name+':'+e.agg),tip:Object.fromEntries(STATE.columns.map(c=>[c.name,c.type]))}});await q.close();return x};
x=await rol('yolculuk.xlsx');ok(x.tarih==='started_at'&&x.ana==='fare'&&!x.ek.length&&x.tip.start_station==='id'&&x.tip.end_station==='id'&&x.tip.Saat==='category','istasyon numarası ve günün saati toplanmıyor, tarih başlangıç',x);
x=await rol('musteri.xlsx');ok(x.tur==='liste'&&x.ana==='risk_score'&&x.agg==='mean'&&x.ek.join()==='BirimFiyat:mean'||x.tur==='liste'&&x.ana==='BirimFiyat'&&x.agg==='mean'&&x.ek.join()==='risk_score:mean','müşteri listesi stok sanılmıyor, puan ve birim fiyat ortalanıyor',x);
for(const f of ['pazarsiz_hafta','hafta_ici']){const q=await b.newPage({locale:'tr-TR'});await q.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));await q.setInputFiles('#file',path.join(D,f+'.xlsx'));await sor(q);
 const m=await q.evaluate(()=>document.querySelector('#ozetPanel .oz-card').innerText);await q.close();ok(m.replace(/[.\s]/g,'').includes('haftası'+B[f].son_tam),f+': son tam hafta gösteriliyor',[m,B[f]])}
await b.close();console.log(bad?bad+' HATA':'TAMAM');process.exit(bad?1:0)})();
