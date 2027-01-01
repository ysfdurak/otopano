/* Eşleşme kontrolü: tarih yazımı, baştaki sıfır, şirket eki ve kısaltma, 13 haneli sayı (26 Aralık 2026).
   Durumlar html/test/eslesme/durumlar.json'da; eklenti aynı dosyayı excel/test/ar/eslesme.py ile sınar, beklenen sonuç ortaktır.
   İkinci bölüm aynı işi gerçek dosya yükleyerek yapar: tarayıcı dosyayı okurken tarih ve sayıları kendisi çevirdiği için
   işlevi doğrudan çağıran sınama tek başına yetmez (ilk ölçüm bu yüzden yanıltıcıydı). */
const {chromium}=require('playwright');const path=require('path'),fs=require('fs'),os=require('os');let bad=0;
const ok=(c,t,x)=>{if(!c)bad++;console.log((c?'ok   ':'HATA ')+t+(c?'':' → '+JSON.stringify(x).slice(0,500)))};
const D=JSON.parse(fs.readFileSync(path.join(__dirname,'eslesme','durumlar.json'),'utf8'));
const HTML='file://'+path.join(__dirname,'..','dist','Otopano.html');
(async()=>{const b=await chromium.launch(process.env.CHROME?{executablePath:process.env.CHROME}:{});
 const p=await b.newPage({locale:'tr-TR'});const e=[];p.on('pageerror',x=>e.push(x.message));await p.goto(HTML);await p.waitForFunction(()=>typeof diagnose==='function');
 /* 1. İşlev düzeyi: eklentinin hücrede gördüğü ham değerlerle (metin metin, sayı sayı, tarih tarih) */
 for(const d of D){
  const r=await p.evaluate(([k,l])=>{const col=v=>{const dt=v.some(x=>x&&typeof x==='object');return {name:'x',type:dt?'date':'category',values:v.map(x=>x&&typeof x==='object'?Date.parse(x.d+'T00:00:00Z'):x)}};
   return diagnose(col(k),col(l)).map(it=>({k:String(it.keyRaw),n:it.reason,l:String(it.listRaw),g:it.safe,t:it.side==='key'?'tablo':'liste',a:it.detail,y:it.newText}))},[d.anahtar,d.liste]);
  const by=new Map(r.map(x=>[x.k,x]));
  const yanlis=d.cift.filter(([k,l])=>{const x=by.get(k);return !x||x.n!==d.neden||x.l!==l||x.g!==d.guvenli||x.t!==d.taraf||(d.ayrinti&&x.a!==d.ayrinti)}).map(([k,l])=>[k,l,by.get(k)]);
  const yok=d.yok.filter(k=>!by.get(k)||by.get(k).n!=='Listede yok').map(k=>[k,by.get(k)]);
  ok(!yanlis.length&&!yok.length&&r.length===d.cift.length+d.yok.length,`${d.ad}: ${d.cift.length+d.yok.length} anahtar`,{yanlis:yanlis.slice(0,3),yok:yok.slice(0,3),sayi:r.length});
 }
 /* Karışık tür (28 Aralık 2026): düzeltme şu an eşleşen satırı bozmaz, geri alınca tür de aynı. Eklenti yarısı aynı dosyayı kullanır. */
 for(const d of JSON.parse(fs.readFileSync(path.join(__dirname,'eslesme','karisik.json'),'utf8'))){
  const r=await p.evaluate(([k,l])=>{const col=v=>({name:'x',type:v.some(x=>x&&x.d)?'date':'category',values:v.map(x=>x&&x.d?Date.parse(x.d+'T00:00:00Z'):x&&x.g?x.g:x)}),K=col(k),L=col(l);
   const et=(c,i)=>{const v=plainOf(c,i);return typeof v+':'+lowerTr(excelStr(v))},es=()=>{const s=new Set(L.values.map((_,i)=>et(L,i)));return K.values.map((_,i)=>s.has(et(K,i)))},tur=c=>c.values.map(v=>typeof v==='string'?'s':c.type==='date'?'d':'n').join('');
   const o={once:es(),ilk:JSON.stringify([K.values,L.values])},lg=[],kx=rowIndex(K),lx=rowIndex(L);
   o.taraf=[...new Set(diagnose(K,L).filter(x=>x.safe).map(x=>(x.side==='list'?replaceIn(L,x.listVal,x.keyVal,lg,lx):replaceIn(K,x.keyVal,x.listVal,lg,kx),x.side==='list'?'liste':'tablo')))].join();
   o.sonra=es();o.tur=[tur(K),tur(L)];for(let i=lg.length-1;i>=0;i--) lg[i][0].values[lg[i][1]]=lg[i][2];o.geri=JSON.stringify([K.values,L.values])===o.ilk;return o},[d.anahtar,d.liste]);
  const say=a=>a.filter(Boolean).length;
  ok(say(r.once)===d.once&&say(r.sonra)===d.sonra&&!r.once.some((x,i)=>x&&!r.sonra[i])&&r.taraf===d.taraf&&r.tur[0]===d.tabloTur&&r.tur[1]===d.listeTur&&r.geri,`karışık · ${d.ad}: ${d.once} → ${d.sonra}`,r);
 }
 /* 13 haneli sayı yazıya çevrilirken bozulmaz; küçük ondalıklı sayılarda eski sonuç aynı */
 const es=await p.evaluate(()=>[excelStr(8690696831125),excelStr(8690438248859),excelStr(0.1+0.2),excelStr(1234.5),excelStr(8690696831125.5),excelStr(-12345678901234)]);
 ok(JSON.stringify(es)===JSON.stringify(['8690696831125','8690438248859','0.3','1234.5','8690696831125.5','-12345678901234']),'büyük sayı yazıya çevrilirken bozulmuyor',es);
 await p.close();
 /* 2. Gerçek akış: iki dosya yüklenir, sonuç yüklenen modelden okunur, güvenli düzeltme uygulanır */
 const XLSX=require('@e965/xlsx'),tmp=fs.mkdtempSync(path.join(os.tmpdir(),'esl'));
 const hucre=v=>v&&typeof v==='object'?{t:'n',v:Date.parse(v.d+'T00:00:00Z')/864e5+25569,z:'dd.mm.yyyy'}:typeof v==='number'?{t:'n',v}:{t:'s',v:String(v),z:'@'};
 const yaz=(f,bas,col)=>{const ws={};ws.A1={t:'s',v:bas};ws.B1={t:'s',v:'Sıra'};col.forEach((v,i)=>{ws['A'+(i+2)]=hucre(v);ws['B'+(i+2)]={t:'n',v:i+1}});ws['!ref']='A1:B'+(col.length+1);const wb=XLSX.utils.book_new();XLSX.utils.book_append_sheet(wb,ws,'Sayfa1');XLSX.writeFile(wb,path.join(tmp,f));return path.join(tmp,f)};
 const akis=async(d)=>{const q=await b.newPage({locale:'tr-TR'});q.on('pageerror',x=>e.push(x.message));await q.goto(HTML);
  await q.setInputFiles('#file',[yaz('tablo.xlsx','Anahtar',d.anahtar),yaz('liste.xlsx','Kod',d.liste)]);await q.waitForFunction(()=>STATE.columns&&!document.getElementById('app').hidden);await q.waitForTimeout(300);
  const r=await q.evaluate(()=>{let k,l,gk,gl;for(const g of groupsOn()){const w=getWS(g);if(wsOf(w,'Anahtar')){k=wsOf(w,'Anahtar');gk=g}if(wsOf(w,'Kod')){l=wsOf(w,'Kod');gl=g}}
   const once=diagnose(k,l);MODEL.active=gk;setMode('fx');MATCH.key='Anahtar';MATCH.g=gl;MATCH.list='Kod';MATCH.items=once;applyMatch(true);
   return {tur:[k.type,l.type],once:once.map(it=>({k:String(it.keyRaw),n:it.reason,l:String(it.listRaw),g:it.safe})),sonra:diagnose(wsOf(getWS(gk),'Anahtar'),wsOf(getWS(gl),'Kod')).reduce((a,x)=>a+x.cnt,0),ileti:MATCH.msg}});
  await q.close();return r};
 const bul=ad=>D.find(x=>x.ad.startsWith(ad));
 for(const ad of ['barkod: tabloda metin ve sonda boşluk','barkod: tabloda sayı, listede metin','tarih: 1.1.2026 ile 01.01.2026','tarih: tabloda 1.1.2026 metin, listede gerçek','tarih: tabloda gerçek tarih, listede 1.1.2026']){
  const r=await akis(bul(ad));ok(r.once.length===0,`gerçek akış · ${ad}: okurken eşleşiyor, kalan yok`,r)}
 for(const ad of ['baştaki sıfır: tabloda sayı','baştaki sıfır: tabloda sıfırsız metin','baştaki sıfır: tabloda sıfırlı metin']){const d=bul(ad),r=await akis(d);
  ok(r.once.length===d.cift.length&&r.once.every(x=>x.n==='Baştaki sıfır eksik'&&x.g)&&r.sonra===0,`gerçek akış · ${ad}: ${d.cift.length} satır bulunuyor, güvenli düzeltmeden sonra kalan yok`,{once:r.once.slice(0,2),sonra:r.sonra,ileti:r.ileti,tur:r.tur})}
 {const d=bul('ad: şirket türü eki'),r=await akis(d),by=new Map(r.once.map(x=>[x.k,x]));
  ok(d.cift.every(([k,l])=>by.get(k)&&by.get(k).l===l&&by.get(k).n==='Ek veya kısaltma farkı'&&!by.get(k).g)&&r.sonra===d.cift.length,`gerçek akış · ad: ${d.cift.length} öneri doğru hedefe, hiçbiri kendiliğinden uygulanmıyor`,{once:r.once.slice(0,3),sonra:r.sonra})}
 /* Değişenler listesi: düzeltme satır satır geri alınır; düzeltmeden sonra elle değişen hücreye dokunulmaz */
 {const d=bul('baştaki sıfır: tabloda sayı'),q=await b.newPage({locale:'tr-TR'});q.on('pageerror',x=>e.push(x.message));await q.goto(HTML);
  await q.setInputFiles('#file',[yaz('tablo.xlsx','Anahtar',d.anahtar),yaz('liste.xlsx','Kod',d.liste)]);await q.waitForFunction(()=>STATE.columns&&!document.getElementById('app').hidden);await q.waitForTimeout(300);
  const r=await q.evaluate(()=>{let gk,gl;for(const g of groupsOn()){const w=getWS(g);if(wsOf(w,'Anahtar'))gk=g;if(wsOf(w,'Kod'))gl=g}
   const K=()=>wsOf(getWS(gk),'Anahtar'),say=()=>diagnose(K(),wsOf(getWS(gl),'Kod')).reduce((a,x)=>a+x.cnt,0);
   MODEL.active=gk;setMode('fx');MATCH.key='Anahtar';MATCH.g=gl;MATCH.list='Kod';const ilk=K().values.slice();MATCH.items=diagnose(K(),wsOf(getWS(gl),'Kod'));applyMatch(true);
   const o={once:ilk.length,degisen:MATCH.changes.length,tablo:!!document.querySelector('#matchChanges tbody tr'),dugme:document.querySelectorAll('#matchChanges button').length,sonra:say()};
   const c0=MATCH.changes[0],[col,row,eski]=c0.cells[0];undoChanges([c0.id]);o.tek={kalan:say(),deger:col.values[row]===eski,liste:MATCH.changes.length,ileti:MATCH.msg};
   const c1=MATCH.changes[0];c1.cells[0][0].values[c1.cells[0][1]]='ELLE';undoChanges(MATCH.changes.map(c=>c.id));
   o.hepsi={liste:MATCH.changes.length,elle:K().values.filter(v=>v==='ELLE').length,ayni:K().values.filter((v,i)=>v===ilk[i]).length,ileti:MATCH.msg,gunluk:(getWS(gk).log||[]).length};return o});
  ok(r.degisen===d.cift.length&&r.tablo&&r.dugme===d.cift.length&&r.sonra===0,`değişenler listesi: ${d.cift.length} düzeltme listede, her birinin Geri al düğmesi var`,r);
  ok(r.tek.kalan===1&&r.tek.deger&&r.tek.liste===d.cift.length-1,'tek satır geri alınınca yalnız o değer eski hâline dönüyor',r.tek);
  ok(r.hepsi.liste===0&&r.hepsi.elle===1&&r.hepsi.ayni===r.once-1&&/dokunulmadı/.test(r.hepsi.ileti)&&r.hepsi.gunluk===0,'tümü geri alınıyor; sonradan elle değişen hücreye dokunulmuyor ve söyleniyor',r.hepsi);await q.close()}
 /* Okurken tek yazıma inen değerler (27 Aralık 2026): 250 ile -250, KIL ile KİL ayrı kalmalı. Beklenenler elle, eklenti aynı dosyayı kullanır */
 const Y=JSON.parse(fs.readFileSync(path.join(__dirname,'eslesme','yazimlar.json'),'utf8'));
 for(const d of Y){const q=await b.newPage({locale:'tr-TR'});q.on('pageerror',x=>e.push(x.message));await q.goto(HTML);
  await q.setInputFiles('#file',yaz('yazim.xlsx','Ad',d.girdi));await q.waitForFunction(()=>STATE.columns&&!document.getElementById('app').hidden);await q.waitForTimeout(100);
  const r=await q.evaluate(()=>({v:[...STATE.columns.find(c=>c.name==='Ad').values],n:MODEL.tables.flatMap(t=>t.notes.map(n=>n.k+' '+n.t))}));
  ok(JSON.stringify(r.v)===JSON.stringify(d.beklenen),'okurken yazım: '+d.ad,r);await q.close()}
 {const S=JSON.parse(fs.readFileSync(path.join(__dirname,'eslesme','eksi_sayi.json'),'utf8')),q=await b.newPage({locale:'tr-TR'});await q.goto(HTML);await q.waitForFunction(()=>typeof diagnose==='function');
  const r=await q.evaluate(L=>L.map(([t])=>looksNumeric(t)?parseNum(t,','):null),S);ok(S.every((x,i)=>x[1]===r[i]),'eksi sayının yazımları',S.map((x,i)=>[...x,r[i]]).filter(x=>x[1]!==x[2]));await q.close()}
 /* Noktalı kod sütunu ve sayı yazımları (27 Aralık 2026): beklenenler elle; eklenti aynı iki dosyayı kullanır */
 {const S=JSON.parse(fs.readFileSync(path.join(__dirname,'eslesme','sayi_yazimi.json'),'utf8')),q=await b.newPage({locale:'tr-TR'});await q.goto(HTML);await q.waitForFunction(()=>typeof diagnose==='function');
  const r=await q.evaluate(L=>L.map(([t])=>[looksNumeric(t)?parseNum(t,','):null,parseNum(t,'.')]),S);ok(S.every((x,i)=>x[1]===r[i][0]&&(x[1]!==null||r[i][1]===null)),`sayı yazımı: ${S.length} yazım, binliğe uymayan sayı değil`,S.map((x,i)=>[...x,...r[i]]).filter(x=>x[1]!==x[2]||x[1]===null&&x[3]!==null));await q.close()}
 /* Karşılaştırma 15 anlamlı haneyle (1 Ocak 2027): hesaplanmış kuruş farkı görünmez, bir kuruş ve 16 haneli kod farkı görünür; eklenti aynı dosyayı kullanır */
 {const S=JSON.parse(fs.readFileSync(path.join(__dirname,'eslesme','karsilastirma.json'),'utf8')),q=await b.newPage({locale:'tr-TR'});await q.goto(HTML);await q.waitForFunction(()=>typeof diagnose==='function');
  const r=await q.evaluate(S=>{const say=(a,b)=>['=','<>','<','>','<=','>='].map(o=>evalCond(a,o,b)),olc=(a,b)=>['=','<>','<','>','<=','>='].map(o=>critMatcher(o+String(b))(a));
   const bek=(a,b,es)=>[es,!es,!es&&a<b,!es&&a>b,es||a<b,es||a>b],Y=[];for(const [a,b,es] of S){const w=JSON.stringify(bek(a,b,es));if(JSON.stringify(say(a,b))!==w||JSON.stringify(olc(a,b))!==w)Y.push([a,b,say(a,b),olc(a,b)])}
   let s=15;const rd=n=>(s=(s*16807)%2147483647)%n,rows=[['Net','KDV','Brüt','Eksik']];for(let i=0;i<1000;i++){const n=1000+rd(5e7),k=100+rd(9e6);rows.push([n/100,k/100,(n+k)/100,(n+k-1)/100])}
   openRows('fatura',rows);const w=getWS('A'),sut=(ad,d)=>{const v=Array.from({length:w.N},(_,i)=>d.value(i));w.cols.push({name:ad,type:'number',values:v});return v},f=p=>FX.arith.build(p,w);
   const T=sut('T',f({x:'Net',y:'KDV',op:'+'})),F=sut('F',f({x:'T',y:'Brüt',op:'-'})),G=sut('G',f({x:'T',y:'Eksik',op:'-'})),B=w.cols.find(c=>c.name==='Brüt').values,E=FX.if.build({x:'F',op:'=',v:'0',yes:'Evet',no:'Hayır'},w);
   return {Y,ham:T.filter((x,i)=>x!==B[i]).length,es:T.filter((x,i)=>evalCond(x,'=',B[i])&&!evalCond(x,'>',B[i])).length,sifir:F.filter(x=>x===0).length,evet:F.filter((_,i)=>E.value(i)==='Evet').length,kurus:G.filter(x=>evalCond(x,'<>',0)).length}},S);
  ok(!r.Y.length&&r.ham>100&&[r.es,r.sifir,r.evet,r.kurus].every(x=>x===1000),'karşılaştırma 15 hane: Net+KDV = Brüt, 1.000 satır',r);await q.close()}
 const csv=(f,o)=>{const y=path.join(tmp,f);fs.writeFileSync(y,'\ufeff'+o.map(r=>r.map(v=>'"'+v+'"').join(';')).join('\r\n')+'\r\n');return y};
 const yukle=async f=>{const q=await b.newPage({locale:'tr-TR'});q.on('pageerror',x=>e.push(x.message));await q.goto(HTML);await q.setInputFiles('#file',f);await q.waitForFunction(()=>STATE.columns&&!document.getElementById('app').hidden);await q.waitForTimeout(150);return q};
 for(const d of JSON.parse(fs.readFileSync(path.join(__dirname,'eslesme','kod_sutunu.json'),'utf8'))){
  const q=await yukle(csv('kod.csv',[['Ad',d.baslik],...d.girdi.map((v,i)=>['Kayıt '+'abcdefghijklmnopqrstuvwxyz'[i%26]+(i<26?'':'x'),v])]));
  const r=await q.evaluate(n=>{const c=STATE.byName.get(n);return {tur:c.type,v:Array.from(c.values),kotu:c.invalid,not:c.kodNot||'',n:STATE.notes.filter(x=>x.k===n+':').map(x=>x.t).join(' '),ray:document.querySelector('.railcols').textContent,ekran:(x=>x&&x.offsetParent?x.innerText:'')(document.getElementById('kodSor'))}},d.baslik);
  const bek=d.tur==='id'||d.tur==='category'?d.girdi:d.deger||r.v,sat=d.girdi.map((v,i)=>i+2).filter((_,i)=>d.deger&&d.deger[i]===null);
  ok(r.tur===d.tur&&JSON.stringify(r.v)===JSON.stringify(bek)&&r.kotu===d.okunamayan&&(d.not?r.not.includes(' '+d.not+' okundu')&&r.ray.includes(r.not):!r.not)&&(d.ekran||/ (binlik|ondalık) okundu/.test(r.not)?r.ekran.includes(d.baslik+': ')&&r.ekran.includes(r.not):!r.ekran)&&(!sat.length||r.n.includes(`Satır: ${sat.join(', ')}.`)),'noktalı sütun: '+d.ad,r);await q.close()}
 /* 10E4 gibi kodlar A-1 gibi işlenir: aynı veri iki yazımla aynı türleri, aynı grafikleri ve aynı özeti verir (1 Ocak 2027: raf grafikleri kayboluyordu) */
 {const U=['10E4','1E5','2E3','7E2','31E4'],M=['A-1','B-2','C-3','D-4','E-5'],sat=K=>Array.from({length:400},(_,i)=>['F'+i,K[(i*i+i)%23%5],'Ürün '+'abcdefg'[i*3%7],String(100+i*37%900)]),cik=[];
  for(const K of [U,M]){const q=await yukle(csv('raf.csv',[['Fiş','Raf','Ürün','Ciro'],...sat(K)]));
   cik.push(await q.evaluate(K=>{const duz=s=>K.reduce((t,k,i)=>t.split(k).join('@'+i),s);return {tur:STATE.columns.map(c=>c.type),grafik:STATE.specs.map(s=>duz(JSON.stringify({...s,id:0}))),ozet:duz(document.getElementById('ozetPanel').innerText.replace(/[^\n]*gibi değerler kod okundu[^\n]*\n?/g,'')),raf:STATE.specs.filter(s=>JSON.stringify(s).includes('"Raf"')).length}},K));await q.close()}
  ok(JSON.stringify(cik[0].tur)===JSON.stringify(cik[1].tur)&&JSON.stringify(cik[0].grafik)===JSON.stringify(cik[1].grafik)&&cik[0].raf>0&&cik[0].ozet.length>100&&cik[0].ozet===cik[1].ozet,'10E4 kodlu dosya A-1 kodlu dosyayla aynı tür, grafik ve özeti verir',cik.map(c=>[c.tur,c.raf,c.grafik.length,c.ozet.length]));
  /* Kod kalsın kırılımı kaldırmaz */
  const q=await yukle(csv('raf.csv',[['Fiş','Yer','Ürün','Ciro'],...sat(U)]));await q.click('#kodSor button >> nth=1');await q.waitForTimeout(200);const r=await q.evaluate(()=>[STATE.byName.get('Yer').type,document.getElementById('kodSor').hidden]);ok(r[0]==='category'&&r[1],'10E4 kodunda Kod kalsın: sütun kırılım kalır, soru kapanır',r);await q.close()}
 /* İngilizce arayüzde de kesin olmayan okuma ilk ekranda yazar; kuşku doğuran tek hücre aykırı diye çıkarılınca not kaybolmaz */
 {const q=await b.newPage({locale:'en-US'});await q.goto(HTML);await q.waitForFunction(()=>typeof diagnose==='function');
  const r=await q.evaluate(()=>{const L=Array.from({length:120},(_,i)=>`${1+i%9}.${200+i*3}`);return [[...L,'99.90','45.10'],[...L,'4321.50']].map(g=>{openRows('d',[['Name','Total'],...g.map((x,i)=>['K'+i%7,x])]);const c=STATE.byName.get('Total'),e=document.getElementById('kodSor');return [c.values[0],e.offsetParent!==null&&/Total: .*read as decimals/.test(e.innerText)]})});
  ok(JSON.stringify(r)==='[[1.2,true],[1.2,true]]','İngilizce arayüz: 1.234 + 99.90 ve tek 4321.50 ilk ekranda söylenir',r);await q.close()}
 /* İlk ekrandaki soru: Sayı yap sütunu sayıya çevirir, Kod kalsın soruyu kapatır */
 {const d=JSON.parse(fs.readFileSync(path.join(__dirname,'eslesme','kod_sutunu.json'),'utf8')).find(x=>x.ekran),V=d.girdi.map(v=>/^\d{1,3}(\.\d{3})+$/.test(v)?+v.replace(/\./g,''):null),f=csv('sor.csv',[['Ad',d.baslik],...d.girdi.map((v,i)=>['Kayıt '+'abcdefghijklmnopqrstuvwxyz'[i],v])]);
  for(const [i,tur] of [[0,'number'],[1,'id']]){const q=await yukle(f);await q.click(`#kodSor button >> nth=${i}`,{timeout:3000}).catch(()=>{});await q.waitForTimeout(200);
   const r=await q.evaluate(n=>({tur:STATE.byName.get(n).type,ws:wsOf(getWS(MODEL.active),n).type,v:Array.from(STATE.byName.get(n).values),acik:!(document.getElementById('kodSor')||{hidden:true}).hidden,ov:STATE.overrides[n]}),d.baslik);
   ok(r.tur===tur&&r.ws===tur&&!r.acik&&r.ov===tur&&(i||JSON.stringify(r.v)===JSON.stringify(V)),'ilk ekrandaki soru: '+(i?'Kod kalsın':'Sayı yap'),r);await q.close()}}
 /* Tür elle Kimlik yapılınca eşleşme ekranı da yazıldığı gibi okur; tablodaki başka düzeltme yerinde kalır */
 {const H=['150.100.200','15.100.300','150.200.100','1.100.400'],q=await yukle([csv('t.csv',[['Fiş','Hesap','Ad'],...[...H,...H].map((v,i)=>['F'+i,v,i%2?'Akın ':'Akin'])]),csv('l.csv',[['Kod','Unvan'],...H.map((v,i)=>[v,'Kayıt '+'abcd'[i]]),['7.01.002','Akın']])]);
  const r=await q.evaluate(async()=>{let gk,gl;for(const g of groupsOn()){const w=getWS(g);if(wsOf(w,'Hesap'))gk=g;if(wsOf(w,'Kod'))gl=g}
   MODEL.active=gk;activate();setMode('match');MATCH.key='Hesap';MATCH.g=gl;MATCH.list='Kod';const say=()=>diagnose(wsOf(getWS(gk),'Hesap'),wsOf(getWS(gl),'Kod')).length;MATCH.items=diagnose(wsOf(getWS(gk),'Hesap'),wsOf(getWS(gl),'Kod'));renderMatch();
   const o={once:say(),panel:document.querySelectorAll('#matchPanel .mxgrp').length};
   const w=getWS(gk),ad=wsOf(w,'Ad');ad.values[0]='Akın Ltd';w.dirty=true;w.edited=true;
   const s=[...document.querySelectorAll('.railcols .colrow')].find(x=>x.querySelector('.colname').textContent==='Hesap').querySelector('select');s.value='id';s.dispatchEvent(new Event('change',{bubbles:true}));await new Promise(z=>setTimeout(z,200));
   o.sonra=say();o.deger=wsOf(getWS(gk),'Hesap').values.slice(0,2);o.ad=wsOf(getWS(gk),'Ad').values[0];o.pano=STATE.byName.get('Hesap').values[0];o.bayat=MATCH.items;
   const s2=[...document.querySelectorAll('.railcols .colrow')].find(x=>x.querySelector('.colname').textContent==='Hesap').querySelector('select');s2.value='number';s2.dispatchEvent(new Event('change',{bubbles:true}));await new Promise(z=>setTimeout(z,200));o.geri=wsOf(getWS(gk),'Hesap').values.slice(0,2);return o});
  ok(r.once===4&&r.sonra===0&&JSON.stringify(r.deger)===JSON.stringify(H.slice(0,2))&&r.ad==='Akın Ltd'&&r.pano===H[0]&&r.bayat===null&&JSON.stringify(r.geri)==='[150100200,15100300]','tür elle Kimlik yapılınca eşleşme de yazıldığı gibi okuyor, öteki düzeltme duruyor, geri alınınca sayı',r);await q.close()}
 /* Aynı türden onaylar tek satırda; toplu onay yalnız o türü uygular, aday belirsizse toplu düğme yok */
 {const q=await b.newPage({locale:'tr-TR'});q.on('pageerror',x=>e.push(x.message));await q.goto(HTML);
  await q.setInputFiles('#file',[yaz('tablo.xlsx','Anahtar',['Ak Gıda Ltd','Boz Yapı','Can Plastik','28.2','10-5','ZZZ','-64','KIL','KIL Döküm','0,75 lt','7-51','Akarsu Cam A.Ş.','Kar payı','202690161','2026.57512']),yaz('liste.xlsx','Kod',['Ak Gıda','Boz Yapı A.Ş.','Can Plastik San','282','105','Vida','64','KİL','KİL Döküm Ltd','075 lt','751','Akarsu Cam Ltd. Şti.','Kâr payı','2026/90161','2026/57512'])]);await q.waitForFunction(()=>STATE.columns&&!document.getElementById('app').hidden);await q.waitForTimeout(300);
  const r=await q.evaluate(()=>{let gk,gl;for(const g of groupsOn()){const w=getWS(g);if(wsOf(w,'Anahtar'))gk=g;if(wsOf(w,'Kod'))gl=g}
   MODEL.active=gk;setMode('match');MATCH.key='Anahtar';MATCH.g=gl;MATCH.list='Kod';MATCH.items=diagnose(wsOf(getWS(gk),'Anahtar'),wsOf(getWS(gl),'Kod'));renderMatch();
   const gr=()=>[...document.querySelectorAll('#matchPanel .mxgrp')].map(x=>[x.querySelector('b').textContent,x.querySelector('.mxsum span').textContent,!!x.querySelector('button'),x.querySelector('details').open]);
   const o={once:gr(),toplu:matchGroups(MATCH.items).filter(g=>g.bulk).flatMap(g=>g.items.map(x=>x.keyRaw)).sort()};[...document.querySelectorAll('#matchPanel .mxgrp')].find(x=>x.dataset.k==='Ek veya kısaltma farkı').querySelector('button').click();o.v=[...wsOf(getWS(gk),'Anahtar').values];o.sonra=gr();return o});
  ok(r.once[0][0]==='Ek veya kısaltma farkı'&&r.once[0][1]==='3 değer, 3 satır'&&r.once[0][2]&&!r.once.some(x=>x[3])&&r.once.at(-1)[0]==='Listede yok'&&!r.once.at(-1)[2],'onaylar türe göre tek satırda, ayrıntı kapalı',r);
  ok(JSON.stringify(r.toplu)===JSON.stringify(['2026.57512','202690161','Ak Gıda Ltd','Boz Yapı','Can Plastik']),'harf, eksi, ondalık, ayrılma yeri, şapka ve şirket türü farkı toplu düğmeye girmiyor',r.toplu);
  ok(JSON.stringify(r.v)===JSON.stringify(['Ak Gıda','Boz Yapı A.Ş.','Can Plastik San','28.2','10-5','ZZZ','-64','KIL','KIL Döküm','0,75 lt','7-51','Akarsu Cam A.Ş.','Kar payı','202690161','2026.57512'])&&r.sonra.length===r.once.length-1,'toplu onay yalnız kendi türünü eşleştiriyor',r);await q.close()}
 /* İndirilen Excel özetinin formülleri (1 Ocak 2027): Excel "="&1E5 ölçütünü 100000 sayar, 10E4'ün tutarı da eklenirdi. Kod sütununda ölçüt metin aranır, süzgeç hücresi metindir.
    Başında ya da sonunda boşluk olan kod ( 1E5 , 007 ) yazı kalır. Eklenti yarısı: excel/test/ar/uslu_kod.py */
 {const sat=[['Ay','Raf','Kategori','Tutar']],K=['1E5','10E4','2E3','31E4','007','012'];let n=0;
  for(const y of [2025,2026])for(let a=1;a<=12;a++)K.forEach((k,i)=>['Mobilya','Tekstil'].forEach((t,j)=>sat.push(['01.'+String(a).padStart(2,'0')+'.'+y,n++%2?k:' '+k+' ',t,String((i+1)*10000+a*100+j*3000+y-2025)])));
  const q=await yukle(csv('bosluklu.csv',sat));
  const bytes=await q.evaluate(()=>Array.from(ozXlsxBytes())),wb=XLSX.read(Buffer.from(bytes),{cellFormula:true,cellNF:true,sheetStubs:true}),oz=wb.Sheets[wb.SheetNames[0]],ve=wb.Sheets.Veri;
  const f=Object.keys(oz).filter(k=>oz[k].f).map(k=>oz[k].f.replace(/&quot;/g,'"').replace(/&amp;/g,'&')).filter(x=>x.includes('v_Raf')&&/SUMIFS/.test(x)),say=re=>f.filter(x=>re.test(x)).length;
  const r={raf:[...new Set(Object.keys(ve).filter(k=>/^B\d+$/.test(k)&&k!=='B1').map(k=>ve[k].t+':'+ve[k].v))].sort(),n:f.length,duz:say(/v_Raf,"="&/),metin:say(/v_Raf,IF\(IFERROR\(AND\(/),suz:say(/v_Raf,IF\([^,]*,"<>"&CHAR\(1\),\$/),diger:say(/v_Kategori,"="&/),bicim:Object.keys(oz).some(k=>oz[k].z==='@')};
  ok(JSON.stringify(r.raf)===JSON.stringify(K.map(x=>'s:'+x).sort()),'boşluklu 1E5 ve 007 kodları indirilen Excel\'in Veri sayfasında yazı kalıyor',r);
  ok(r.duz===0&&r.metin>0&&r.suz===0&&r.diger>0&&r.bicim,'indirilen Excel özetinde 1E5 ölçütü 10E4 ile toplanmıyor',r);
  /* 012 ile 12, son hanesi farklı iki SSCC de Excel'de aynı sayıdır: indirilen özetin her formülü Excel kuralını taklit eden betikle denetlenir */
  const py=(...x)=>require('child_process').spawnSync('python3',[path.join(__dirname,'../../excel/test/sumifs_benzet.py'),...x],{encoding:'utf8'}),ik=path.join(tmp,'ikiz.xlsx'),oz2=path.join(tmp,'ikiz_ozet.xlsx');py('--uret',ik);
  const q2=await yukle(ik);fs.writeFileSync(oz2,Buffer.from(await q2.evaluate(()=>Array.from(ozXlsxBytes()))));await q2.close();
  const d=py(oz2,'Raf');ok(d.status===0,'indirilen özette 012, 12, 1E5, 10E4 ve uzun barkodlar yalnız kendi satırını sayıyor, kırılım toplamı genel toplamı veriyor',(d.stdout+d.stderr).slice(0,450));await q.close()}
 /* 6.000 rastgele sütun (işaretler, baştaki sıfır, E, tarih gibi yazılar, uzun barkod): her kod tam kendi satırlarını tutar, toplamları genel toplamdır.
    Eklenti aynı üreteçten geçer: excel/test/ar/uslu_kod.py */
 {const py=(...x)=>require('child_process').spawnSync('python3',[path.join(__dirname,'../../excel/test/sumifs_benzet.py'),...x],{encoding:'utf8'}),sf=path.join(tmp,'sut.json'),cf=path.join(tmp,'rast.json');py('--sutunlar','6000','20270101',sf);
  const q=await b.newPage({locale:'tr-TR'});await q.goto(HTML);await q.waitForFunction(()=>typeof diagnose==='function');
  const r=await q.evaluate(S=>({sutunlar:S,metin:true,bayrak:S.map(k=>twinCodes(k.filter(x=>x.t==='s').map(x=>x.v))?1:0),sablon:{0:expCrit('B1')}}),JSON.parse(fs.readFileSync(sf,'utf8'))).catch(e=>({hata:String(e)}));await q.close();fs.writeFileSync(cf,JSON.stringify(r));
  const d=py('--rastgele',cf);ok(d.status===0&&parseInt(d.stdout)>5000,'6.000 rastgele sütunda her kod yalnız kendi satırını tutuyor',(r.hata||'')+(d.stdout+d.stderr).slice(0,500))}
 /* İngilizcede düzeltme iletisi baştan sona İngilizce; Türkçede yazılıp dil değişince de */
 {const q=await b.newPage({locale:'en-US'});q.on('pageerror',x=>e.push(x.message));await q.goto(HTML);
  await q.setInputFiles('#file',[yaz('tablo.xlsx','Anahtar',['TR31936L','TR31936L','N.36.7','28.2']),yaz('liste.xlsx','Kod',['TR-31936/L','N.36.07','282'])]);await q.waitForFunction(()=>STATE.columns&&!document.getElementById('app').hidden);await q.waitForTimeout(300);
  const r=await q.evaluate(()=>{let gk,gl;for(const g of groupsOn()){const w=getWS(g);if(wsOf(w,'Anahtar'))gk=g;if(wsOf(w,'Kod'))gl=g}
   MODEL.active=gk;setMode('match');MATCH.key='Anahtar';MATCH.g=gl;MATCH.list='Kod';MATCH.items=diagnose(wsOf(getWS(gk),'Anahtar'),wsOf(getWS(gl),'Kod'));applyMatch(true);return {ileti:MATCH.msg,ceviri:trS('6 hücre düzeltildi. 27 satır hâlâ eşleşmiyor.')+' '+trS('6 hücre düzeltildi. Tüm satırlar eşleşti.')}});
  await q.waitForTimeout(200);r.panel=await q.innerText('#matchPanel');
  r.kalan=r.panel.split('\n').filter(x=>/[ğşıİ]|hücre|kontrol/.test(x)&&!/tablo|liste|Sıra/.test(x));ok(r.ileti==='2 cells fixed. 2 rows still do not match.'&&r.ceviri==='6 cells fixed. 27 rows still do not match. 6 cells fixed. All rows matched.'&&!r.kalan.length,'İngilizcede düzeltme iletisi ve açıklamalar İngilizce',r);await q.close()}
 ok(!e.length,'sayfa hatası yok',e);
 await b.close();console.log(bad?bad+' HATA':'TAMAM');process.exit(bad?1:0)})();
