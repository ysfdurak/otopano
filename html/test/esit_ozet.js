/* Web–eklenti eşitliği (OTO-04): aynı dosyada iki sürüm aynı sayıyı söyler.
   Beklenen değerler oz/esit_beklenen.json'da. Bu test web'i, excel/test/ar/esit_ozet.py eklentiyi aynı dosyayla karşılaştırır:
   biri değişip öteki değişmezse ikisinden biri kırmızı olur. Hesap bilerek değiştiyse: node test/esit_ozet.js --yaz, sonra eklenti testi.
   İki dosyada Ekim 2026 ayrıca dosyadan doğrudan toplanır; beklenen sayı yalnız programın kendi çıktısı değildir. */
const {chromium}=require('playwright');const path=require('path'),fs=require('fs');
const D=path.join(__dirname,'oz'),J=path.join(D,'esit_beklenen.json');
const DOSYA=['1_satis.csv','3_stok.xlsx','4_stok_haftalik.csv','5_ik.csv','6_kisa_donem.csv','7_ara_toplamli.csv'];
/* Bir ayın toplamı, dosya metninden (program kullanılmadan). 6'da Kasım yarımdır, özet son tam ayı (Ekim) gösterir. 7'de ara toplam satırları var, beklenen 1 ile aynı veridir. */
const ayTop=(f,olcu,ay)=>{const L=fs.readFileSync(path.join(D,f),'utf8').replace(/^\uFEFF/,'').trim().split(/\r?\n/).map(x=>x.split(';')),c=L[0].indexOf(olcu);
 const a={};L.slice(1).forEach(r=>{const m=/^\d\d\.(\d\d)\.(\d{4})$/.exec(r[0]);if(m)a[m[2]+m[1]]=(a[m[2]+m[1]]||0)+Number(r[c])});return a[ay]};
(async()=>{const b=await chromium.launch(),o={};
for(const f of DOSYA){const p=await b.newPage({locale:'tr-TR'});await p.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));await p.setInputFiles('#file',path.join(D,f));await p.waitForFunction(()=>document.querySelector('#ozetPanel .oz-card'));
 o[f]=await p.evaluate(()=>{const m=ozModel(),y=m.cards.find(c=>c.l==='Yılbaşından beri'),pct=c=>{const x=c&&c.d&&/[+−-]?%[\d,.]+/.exec(c.d[1]);return x?x[0].replace('−','-'):null};
  const k=m.cards.find(c=>c.l==='Kalem'||c.l==='Kayıt'),r=x=>Math.round(x*100)/100;
  return {tur:m.kind,ana:m.kind==='liste'?null:r(m.headV),degisim:pct(m.cards[0]),yilbasi:y?r(y.spark.at(-1)):null,yilbasi_degisim:pct(y),adet:k&&m.kind!=='zaman'?Number(k.v.replace(/\./g,'')):null}});await p.close()}
await b.close();let bad=0;const ok=(c,t,x)=>{if(!c)bad++;console.log((c?'ok   ':'HATA ')+t+(c?'':' → '+JSON.stringify(x)))};
if(process.argv.includes('--yaz')){fs.writeFileSync(J,JSON.stringify(o,null,1)+'\n');console.log('yazıldı',J)}
const B=JSON.parse(fs.readFileSync(J));
for(const f of DOSYA) ok(JSON.stringify(o[f])===JSON.stringify(B[f]),f+': web özeti beklenenle aynı',[o[f],B[f]]);
ok(B['1_satis.csv'].ana===ayTop('1_satis.csv','Tutar','202610'),'1_satis.csv: Ekim 2026 dosyadan toplananla aynı',[B['1_satis.csv'].ana,ayTop('1_satis.csv','Tutar','202610')]);
ok(B['6_kisa_donem.csv'].ana===ayTop('6_kisa_donem.csv','Satış Tutarı','202610'),'6_kisa_donem.csv: Ekim 2026 dosyadan toplananla aynı',[B['6_kisa_donem.csv'].ana,ayTop('6_kisa_donem.csv','Satış Tutarı','202610')]);
ok(B['7_ara_toplamli.csv'].ana===B['1_satis.csv'].ana,'ara toplamlı dosya iki kez saymaz');
console.log(bad?bad+' HATA':'TAMAM');process.exit(bad?1:0)})();
