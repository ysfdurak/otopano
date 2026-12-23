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
   /* Sayfa kapsamlı ada başka addan başvuru sayfa adıyla olmalı; yoksa gerçek Excel'de bütün özet #NAME? (23 Aralık 2026) */
   const ads=[...r['workbook.xml'].matchAll(/<definedName name="([^"]+)" localSheetId="0">([^<]*)</g)].map(m=>[m[1],m[2]]),kotu=ads.filter(([,f])=>ads.some(([m])=>!m.startsWith('_')&&new RegExp(`(^|[^!\\w])${m}\\b`).test(f)));
   ok(ads.length>1&&!kotu.length,`${dil} ${ad}: adlar arası başvuru sayfa adıyla`,kotu);
   if(ad==='zaman') ok(/<conditionalFormatting sqref="[A-Z]+8:[A-Z]+12"/.test(r['sheet1.xml']),`${dil}: elle hedef kartı koşullu`)}
  await p.close()}
 await b.close();console.log(bad?bad+' HATA':'TAMAM');process.exit(bad?1:0)})();
