/* Excel'e inen özetin görünümü: her grafikte veri etiketi var, değer ekseni ve kılavuz yok; elle hedef girilmeden boş kart durmaz. */
const {chromium}=require('playwright');const path=require('path');let bad=0;
const ok=(c,t,x)=>{if(!c)bad++;console.log((c?'ok   ':'HATA ')+t+(c?'':' → '+JSON.stringify(x)))};
(async()=>{const b=await chromium.launch();
 for(const dil of ['tr-TR','en-US']){const p=await b.newPage({locale:dil});await p.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));
  for(const [ad,rows] of [['zaman',[['Tarih','Bölge','Ürün','Tutar'],...Array.from({length:240},(_,i)=>[`2025-${String(1+i%12).padStart(2,'0')}-0${1+i%9}`,'B'+i%4,'Ü'+i%6,100+i*37%900])]],['liste',[['Bölge','Tutar'],...Array.from({length:40},(_,i)=>['B'+i%5,50+i*13%400])]]]){
   const r=await p.evaluate(({ad,rows})=>{openRows(ad,rows);setMode('ozet');const cfb=XLSX.CFB.read(ozXlsxBytes(),{type:'array'}),dec=new TextDecoder(),o={};
    cfb.FullPaths.forEach((n,i)=>{if(/charts\/chart\d+\.xml$|sheet1\.xml$|workbook\.xml$/.test(n))o[n.split('/').pop()]=dec.decode(new Uint8Array(cfb.FileIndex[i].content))});return o},{ad,rows});
   const ch=Object.entries(r).filter(([n])=>n.startsWith('chart'));ok(ch.length>0,`${dil} ${ad}: ${ch.length} grafik`);
   ch.forEach(([n,x])=>{ok(x.includes('<c:showVal val="1"/>'),`${dil} ${ad} ${n}: veri etiketi`);const v=x.match(/<c:valAx>[\s\S]*?<\/c:valAx>/)[0];ok(v.includes('<c:delete val="1"/>')&&!v.includes('majorGridlines'),`${dil} ${ad} ${n}: değer ekseni ve kılavuz yok`)});
   const cub=ch.filter(([,x])=>x.includes('<c:barDir val="bar"/>')),sabit=cub.filter(([,x])=>x.includes('<c:min val="0"/>'));
   ok(sabit.length===cub.filter(([,x])=>!/Ne değişti|What changed/.test(x)).length&&!sabit.some(([,x])=>/Ne değişti|What changed/.test(x)),`${dil} ${ad}: çubuklar sıfırdan başlar, fark grafiği serbest`,[cub.length,sabit.length]);
   /* Sayfa kapsamlı ada başka addan başvuru sayfa adıyla olmalı; yoksa gerçek Excel'de bütün özet #NAME? (23 Aralık 2026) */
   const ads=[...r['workbook.xml'].matchAll(/<definedName name="([^"]+)" localSheetId="0">([^<]*)</g)].map(m=>[m[1],m[2]]),kotu=ads.filter(([,f])=>ads.some(([m])=>!m.startsWith('_')&&new RegExp(`(^|[^!\\w])${m}\\b`).test(f)));
   ok(ads.length>1&&!kotu.length,`${dil} ${ad}: adlar arası başvuru sayfa adıyla`,kotu);
   if(ad==='zaman') ok(/<conditionalFormatting sqref="[A-Z]+8:[A-Z]+12"/.test(r['sheet1.xml']),`${dil}: elle hedef kartı koşullu`)}
  await p.close()}
 /* Adet / Ciro yüzdesi anlamsızdır, adet başına ciro okunur; hata / işlem gibi iki sayımda pay yüzdesi kalır (24 Aralık 2026) */
 {const p=await b.newPage({locale:'tr-TR'});await p.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));
  const r=await p.evaluate(()=>{const f=(a,b,k)=>{openRows('x',[['Tarih','Bölge',a,b],...Array.from({length:400},(_,i)=>{const n=1+i*7%12;return [`2025-${String(1+i%12).padStart(2,'0')}-0${1+i%9}`,'B'+i%4,n,n*k+i%5]})]);setMode('ozet');const q=ozRoles().ratios[0];return q?[q.l,!!q.pct,document.querySelectorAll('.oz-svg .oz-pl').length]:null};return [f('Adet','Ciro (TL)',150),f('Hata','İşlem',40),f('Adet','Ciro (TL)',96.37),f('Adet','Mesafe',7.37)]});
  ok(r[0]&&r[0][0]==='Ciro (TL) / Adet'&&!r[0][1],'para ölçüsünde adet başına tutar',r[0]);ok(r[1]&&r[1][0]==='Hata / İşlem'&&r[1][1],'iki sayımda pay yüzdesi',r[1]);ok(r[0]&&r[0][2]>3,'aylık çizgide değer etiketleri',r[0]);
  /* Gerçek tutar kuruşludur; kart orada da gelmeli (24 Aralık 2026, gerçek Excel denemesi) */
  ok(r[2]&&r[2][0]==='Ciro (TL) / Adet','kuruşlu tutarda da adet başına ciro',r[2]);ok(r[3]===null,'para olmayan kesirli ölçüde oran kurulmaz',r[3]);await p.close()}
 await b.close();console.log(bad?bad+' HATA':'TAMAM');process.exit(bad?1:0)})();
