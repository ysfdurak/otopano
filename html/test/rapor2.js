/* Zor raporlar: çok tablolu sayfa, ay sayfaları, karışık para birimi, anket, hafta ve gün başlıkları, raporun kendi toplamlarını denetleme.
   Doğru cevaplar dosyalar üretilirken hesaplanır (rapor2/uret.py → beklenen.json); programdan okunmaz. */
const {chromium}=require('playwright');const path=require('path');const D=path.join(__dirname,'rapor2'),B=require(D+'/beklenen.json');
const URL='file://'+path.join(__dirname,'..','dist','Otopano.html');let bad=0;
const ok=(c,t,x)=>{if(!c)bad++;console.log((c?'ok   ':'HATA ')+t+(c||x===undefined?'':' → '+JSON.stringify(x)))},near=(a,b)=>Math.abs(a-b)<=Math.abs(b)*1e-6+1e-6;
(async()=>{const b=await chromium.launch(),errs=[];let shots=process.env.SHOT;
 const open=async(f,loc='tr-TR')=>{const p=await (await b.newContext({locale:loc,viewport:{width:1280,height:900}})).newPage();p.on('pageerror',e=>errs.push(f+': '+e.message));p.on('console',m=>m.type()==='error'&&errs.push(f+': '+m.text()));
  await p.goto(URL);await p.setInputFiles('#file',[].concat(f).map(x=>path.join(D,x)));await p.waitForFunction(()=>!document.getElementById('sheetPick').hidden||document.querySelector('#ozetPanel .oz-card'));
  if(await p.locator('#sheetPick').isVisible()) await p.click('#sheetPick .btn.main');await p.waitForSelector('#ozetPanel .oz-card');if(shots) await p.screenshot({path:shots+'/'+[].concat(f)[0]+'_'+loc.slice(0,2)+'.png'});return p};
 const S=p=>p.evaluate(()=>{const m=ozModel();const sums={};STATE.columns.filter(c=>c.type==='number').forEach(c=>{sums[c.name]=c.values.reduce((a,x)=>a+(x||0),0)});
  return {n:STATE.N,cols:STATE.columns.map(c=>c.name+':'+c.type),sums,head:m.headV,period:m.period,cards:m.cards.map(c=>c.l+'|'+c.v),audit:STATE.audit,cur:STATE.cur,flt:Object.fromEntries(Object.entries(STATE.filters).map(([k,s])=>[k,[...s]])),br:(m.breaks||[]).map(b=>[b.col.name,b.rows.slice(0,5)]),text:document.querySelector('#ozetPanel').innerText,notes:STATE.notes.map(n=>n.k+' '+n.t)}});
 let p=await open('ay_sayfalari_2026.xlsx'),s=await S(p);
 ok(near(s.sums['Satış'],B.ay.toplam),'ay sayfaları: üç ay birlikte geliyor',s.sums);ok(s.period==='Mar 2026'&&near(s.head,B.ay.mart),'ay sayfaları: Mart ayrı dönem, yıl dosya adından',[s.period,s.head]);
 p=await open('sube_sayfalari.xlsx');s=await S(p);ok(near(s.sums['Satış'],B.sube.toplam)&&!s.cols.some(c=>/^Dönem/.test(c)),'şube sayfaları birleşiyor, tarihi olan tabloya dönem eklenmiyor',s.cols);
 p=await open('iki_tablo.xlsx');s=await S(p);ok(s.sums['Adet']===B.iki.adet&&s.n===4,'iki tablo: karışmıyor',[s.sums,s.n]);ok(/2 ayrı tablo/.test(s.notes.join())&&/ayrı tablo/.test(s.text),'iki tablo: özette söyleniyor',s.notes);
 ok(await p.evaluate(()=>{const t=MODEL.tables[1];MODEL.active=t.group;activate();return STATE.byName.get('Saat').values.reduce((a,b)=>a+b,0)})===B.iki.saat,'iki tablo: ikincisi seçilebiliyor');
 p=await open('yan_yana_tablo.xlsx');s=await S(p);ok(s.sums['Adet']===B.yanyana.adet&&s.n===7&&!s.cols.join().includes('Ciro'),'yan yana iki tablo ayrılıyor',s.cols);
 p=await open('sube_bloklari.xlsx');s=await S(p);ok(near(s.sums['Koli'],B.blok.koli)&&s.cols.includes('Bölüm:category'),'tekrar eden başlık: şubeler tek tabloda, ad sütun oluyor',[s.cols,s.sums]);
 ok(near((s.br.flatMap(x=>x[1]).find(r=>r.k==='İzmir')||{}).v,B.blok.izmir),'tekrar eden başlık: İzmir toplamı',s.br);ok(s.audit&&s.audit.ok===B.blok.denetim&&!s.audit.bad.length&&/Toplamlar tutuyor/.test(s.text),'denetim: 7 toplam tutuyor',s.audit);
 p=await open('yanlis_toplam.xlsx');s=await S(p);const x=(s.audit||{bad:[]}).bad;ok(x.length===2&&x[0].said===B.yanlis.yazan&&x[0].calc===B.yanlis.satis,'denetim: yanlış genel toplam yakalanıyor',s.audit);
 ok(x.length===2&&x[0].why.includes(B.yanlis.satir+'. satır')&&x[1].why.includes(B.yanlis.metinSatir+'. satır')&&/metin/.test(x[1].why),'denetim: nedeni doğru satırla söyleniyor',x.map(y=>y.why));
 ok(await p.evaluate(()=>!ozPrintClone().textContent.includes('tutmuyor')),'denetim uyarısı yöneticinin çıktısına girmiyor');
 p=await open('satir_toplami_2026.xlsx');s=await S(p);ok(near(s.sums['Satış'],B.satir.toplam)&&s.audit&&s.audit.bad.length===1&&s.audit.bad[0].no===B.satir.no&&s.audit.ok===5,'denetim: satır toplamı',[s.sums,s.audit]);
 p=await open('para_sutunu.xlsx');s=await S(p);ok(s.flt['Para birimi']&&s.flt['Para birimi'][0]==='TL'&&/yalnız TL/.test(s.text),'para birimi: TL ile açılıyor',s.flt);
 const m1=await p.evaluate(()=>{const m=STATE.byName.get('Tutar').values,c=STATE.byName.get('Para birimi').values,k=computeMask(null);let t=0;m.forEach((v,i)=>{if(k[i])t+=v});return t});ok(m1===B.para.TL,'para birimi: yalnız TL toplanıyor',[m1,B.para]);
 await p.locator('.oz-curb .btn',{hasText:'USD'}).click();ok(await p.evaluate(()=>{const m=STATE.byName.get('Tutar').values,k=computeMask(null);let t=0;m.forEach((v,i)=>{if(k[i])t+=v});return t})===B.para.USD,'para birimi: USD düğmesi');
 await p.evaluate(()=>{delete STATE.filters['Para birimi'];renderAll()});ok(/farklı para birimleri birlikte toplanıyor/.test(await p.innerText('#ozetPanel')),'para birimi: süzgeç kalkınca uyarıyor');
 p=await open('para_metin.xlsx');s=await S(p);ok(s.cur&&s.cur.vals[0]==='TL'&&near(await p.evaluate(()=>{const m=STATE.byName.get('Tutar').values,k=computeMask(null);let t=0;m.forEach((v,i)=>{if(k[i])t+=v});return t}),B.paraMetin.TL),'para birimi hücrede yazıyor',s.cur);
 p=await open('para_bicim.xlsx');s=await S(p);ok(s.cur&&near(await p.evaluate(()=>{const m=STATE.byName.get('Tutar').values,k=computeMask(null);let t=0;m.forEach((v,i)=>{if(k[i])t+=v});return t}),B.paraBicim.TL)&&s.cur.vals.includes('EUR'),'para birimi Excel biçiminde',s.cur);
 p=await open('haftalar_2026.xlsx');s=await S(p);const hv=Object.entries(s.sums)[0];ok(near(hv[1],B.hafta.toplam)&&near(s.head,B.hafta.son)&&/2 Kas 2026/.test(s.period),'haftalar: son hafta 45 (2 Kasım)',[s.sums,s.head,s.period]);
 p=await open('gunler.xlsx');s=await S(p);ok(near(Object.values(s.sums)[0],B.gun.toplam)&&/30.11.2026/.test(s.period),'gün başlıkları: 30 Kasım son gün',[s.sums,s.period]);
 p=await open('anket.xlsx');s=await S(p);ok(near(await p.evaluate(()=>{const v=STATE.byName.get('Puan').values;return v.reduce((a,b)=>a+b,0)/v.length}),B.anket.ort)&&s.cols.includes('Soru:category'),'anket: ortalama',s.cards);
 ok(near((s.br.flatMap(x=>x[1]).find(r=>r.k==='Soru 1')||{}).v,B.anket.s1)&&/80 kişi, 3 soru/.test(s.text),'anket: soru ortalaması',s.br);
 /* İngilizce: aynı sayılar, Türkçe sızıntı yok */
 for(const f of ['yanlis_toplam.xlsx','para_sutunu.xlsx','anket.xlsx','iki_tablo.xlsx','ay_sayfalari_2026.xlsx']){const a=await S(await open(f)),e=await S(await open(f,'en-US'));ok(near(a.head||0,e.head||0)&&JSON.stringify(Object.values(a.sums))===JSON.stringify(Object.values(e.sums)),'EN = TR: '+f,[a.head,e.head]);
  const leak=e.text.match(/(satır|toplam|yazıyor|Dikkat|tutuyor|kişi|yanıt|Özet|yalnız)[^\n]*/i);ok(!leak||/^(Genel )?Toplam/i.test(leak[0]),'EN sızıntı yok: '+f,leak&&leak[0])}
 ok(!errs.length,'konsol hatası yok',errs);await b.close();console.log(bad?bad+' HATA':'TAMAM');process.exit(bad?1:0)})().catch(e=>{console.error(e);process.exit(1)});
