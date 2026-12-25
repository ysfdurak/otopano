/* Sayının anlamı ve ana sayı sorusu, web tarafı: test/oz/anlam_beklenen.json'daki sayılar (anlam_uret.py programdan bağımsız hesaplar)
   web'de de çıkıyor mu. Aynı dosyaları eklentide excel/test/ar/anlam.py açar; biri değişip öteki unutulursa biri kırmızı olur. */
const {chromium}=require('playwright');const path=require('path'),fs=require('fs');
const D=path.join(__dirname,'oz'),B=JSON.parse(fs.readFileSync(path.join(D,'anlam_beklenen.json'),'utf8'));
let hata=0;const ok=(c,m,x)=>{console.log((c?'ok   ':'HATA ')+m+(c?'':' → '+JSON.stringify(x)));if(!c)hata++};
(async()=>{const b=await chromium.launch();
 for(const [f,e] of Object.entries(B)){
  const p=await (await b.newContext({locale:'tr-TR'})).newPage();await p.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));await p.setInputFiles('#file',path.join(D,f));
  await p.waitForSelector('#ozetPanel .oz-card, #ozetPanel .oz-ask');
  const sordu=!!(await p.$('#ozetPanel .oz-ask'));ok(sordu===e.sorar,f+(e.sorar?': emin olmadığı için soruyor':': emin, sormuyor'),sordu);
  if(sordu){await p.click('#ozetPanel .oz-askrow .btn.main');await p.waitForSelector('#ozetPanel .oz-card')}
  const x=await p.evaluate(()=>{const m=ozModel(),R=m.R;return {ana:R.main&&R.main.name,agg:R.agg,v:m.headV,liste:R.main?R.main.values.reduce((a,v)=>a+(v||0),0):null,tur:R.profile,kart:m.cards.map(c=>c.l),tip:Object.fromEntries(STATE.columns.map(c=>[c.name,c.type])),ek:(R.extra||[]).map(c=>c.name+':'+c.agg)}});
  ok(x.ana===e.ana&&x.agg===e.agg,f+': ana sayı '+e.ana,x);
  ok(Math.abs((x.tur==='liste'?x.liste:x.v)-e.deger)<.01,f+': ana sayının değeri bağımsız hesapla aynı',[x.v,x.liste,e.deger]);
  if(e.oynama){const cu=await p.textContent('#ozetPanel .oz-lead'),az=/karşılaştırma için az/.test(cu),sakin=/olağan oynaması içinde/.test(cu);
   ok({az:az&&!sakin&&!/göre/.test(cu),sakin:sakin&&!az,belirgin:!az&&!sakin&&/göre/.test(cu)}[e.oynama],f+': değişim "'+e.oynama+'" okunuyor',cu)}
  if(e.bant){const cu=await p.textContent('#ozetPanel .oz-lead'),mb=/±%?([\d.,]+)/.exec(cu);ok(mb&&Math.abs(parseFloat(mb[1].replace(',','.'))-e.bant)<.11,f+': olağan oynama bandı bağımsız hesapla aynı (±%'+e.bant+')',cu)}
  for(const n of e.olcu_degil) ok(x.tip[n]!=='number'&&!x.kart.some(k=>k.startsWith(n)),f+': '+n+' ölçü değil, kartlarda yok',[x.tip[n],x.kart]);
  for(const n of e.toplanmaz) ok(!x.ek.includes(n+':sum')&&x.ana!==n,f+': '+n+' toplanmıyor',x.ek);
  if(f==='anlam_oda.csv'){await p.click('#ozetPanel .oz-chosen .btn');await p.waitForSelector('#ozetPanel .oz-ask');await p.click('#ozetPanel .oz-askrow:last-child .btn');await p.waitForSelector('#ozetPanel .oz-card');
   const y=await p.evaluate(()=>{const m=ozModel();return {ana:m.R.main,v:m.headV,kart:m.cards.map(c=>c.l)}});ok(y.ana===null&&y.v===e.kayit_son_ay&&!y.kart.includes('Oda'),f+': "Kayıtları say" denince Oda toplanmıyor, son ay '+e.kayit_son_ay+' kayıt',y)}
  await p.close()}
 await b.close();console.log(hata?hata+' HATA':'TAMAM');process.exit(hata?1:0)})();
