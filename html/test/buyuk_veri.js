/* Büyük dosya: 150 bin satırda bütün grafik türleri çiziliyor, bütün dönüştürme araçları çalışıyor, sayılar bağımsız hesapla aynı mı?
   Math.max(...dizi) ve push(...dizi) 125-130 bin elemandan sonra yığını taşırır; küçük örnekte görünmez (23 Aralık 2026,
   254.133 satırlık gerçek satışta medyan, eğilim çizgisi ve yoğunluk eğrisi çizilmiyordu). */
const {chromium}=require('playwright');const path=require('path'),fs=require('fs'),os=require('os');
const N=150000;let s=7;const rnd=()=>{s=(s*1664525+1013904223)>>>0;return s/4294967296};
const ULKE=['Türkiye','Almanya','Fransa','İspanya'],sat=['InvoiceNo,StockCode,Quantity,InvoiceDate,CustomerID,Country,Amount'];
let top=0,enb=-Infinity;const mik={};
for(let i=0;i<N;i++){const u=ULKE[rnd()<.9?0:1+Math.floor(rnd()*3)],q=1+Math.floor(rnd()*60),a=Math.round(rnd()*90000)/100,g=new Date(Date.UTC(2025,Math.floor(rnd()*12),1+Math.floor(rnd()*28)));
  top+=Math.round(a*100);if(a>enb)enb=a;(mik[u]=mik[u]||[]).push(q);
  sat.push([536365+Math.floor(i/6),20000+Math.floor(rnd()*4000),q,g.toISOString().slice(0,10),12000+Math.floor(rnd()*4300),u,a.toFixed(2)].join(','))}
const med=a=>{a=a.slice().sort((x,y)=>x-y);const m=a.length>>1;return a.length%2?a[m]:(a[m-1]+a[m])/2};
const dosya=path.join(fs.mkdtempSync(path.join(os.tmpdir(),'oto-')),'buyuk.csv');fs.writeFileSync(dosya,sat.join('\n'));
let bad=0;const ok=(c,t,x)=>{if(!c)bad++;console.log((c?'ok   ':'HATA ')+t+(c?'':' → '+JSON.stringify(x)))};
(async()=>{const b=await chromium.launch(process.env.CHROME?{executablePath:process.env.CHROME}:{}),p=await b.newPage({locale:'tr-TR'});p.setDefaultTimeout(180000);const hata=[];p.on('pageerror',e=>hata.push(e.message));
  await p.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));const t0=Date.now();await p.setInputFiles('#file',dosya);
  await p.waitForFunction(()=>typeof STATE!=='undefined'&&STATE.columns&&STATE.columns.length>5&&document.querySelectorAll('.panel').length>0);
  ok(Date.now()-t0<60000,'150 bin satır 60 saniyeden kısa sürede açılıyor',Date.now()-t0);
  const r=await p.evaluate(()=>{const C=n=>STATE.columns.find(c=>c.name===n),mask=computeMask(null),o={N:STATE.N,tip:Object.fromEntries(STATE.columns.map(c=>[c.name,c.type])),top:0,grafik:0,g:[],arac:0,a:[]};
    for(const v of C('Amount').values)o.top+=Math.round(v*100);
    for(const k of allCandidates()){o.grafik++;try{buildChart(mkSpec({...k.s}),mask,'t')}catch(e){o.g.push(k.title+': '+e.message)}}
    const grup={};C('Country').values.forEach((u,i)=>{(grup[u]=grup[u]||{n:0,list:[]}).list.push(C('Quantity').values[i])});
    o.med={};for(const u in grup)o.med[u]=finish(Object.assign(newAcc(),{n:grup[u].list.length,list:grup[u].list}),'median');
    const e=Object.entries(grup).map(([u,g])=>[u,Object.assign(newAcc(),{n:g.list.length,rows:g.list.length,list:g.list})]);o.diger=foldTop(e.concat(e.map(([u,a])=>[u+'2',a])),1,C('Quantity'),'median').rest.v;
    const w={cols:STATE.columns,N:STATE.N};
    for(const id in FX){const d=FX[id],q={};(d.fields||[]).forEach((f,i)=>{q[f.k]=f.def!==undefined?f.def:f.t==='col'?(/tarih/i.test(f.label)?'InvoiceDate':i%2?'Quantity':'Amount'):f.t==='select'?(f.options&&f.options[0]&&f.options[0][0]):f.t==='cols'?['Country']:'1'});
      o.arac++;try{const x=d.build(q,w);if(x&&x.value)for(let i=0;i<3;i++)x.value(i)}catch(e){if(e instanceof RangeError)o.a.push(id+': '+e.message)}}
    o.enb=enBuyuk(C('Amount').values);return o});
  ok(r.N===N,'satır sayısı',r.N);ok(r.top===top,'Amount toplamı kuruşu kuruşuna',[r.top,top]);ok(r.enb===enb,'en büyük değer',[r.enb,enb]);
  ok(r.grafik>20&&!r.g.length,r.grafik+' grafik önerisinin hepsi çiziliyor',r.g);ok(r.arac>100&&!r.a.length,r.arac+' dönüştürme aracı yığını taşırmıyor',r.a);
  for(const u in mik)ok(r.med[u]===med(mik[u]),'medyan '+u,[r.med[u],med(mik[u])]);
  ok(typeof r.diger==='number','"Diğer" grubunun medyanı hesaplanıyor',r.diger);
  ok(['InvoiceNo','StockCode','CustomerID'].every(k=>r.tip[k]==='id'),'boşluksuz yazılmış numara başlıkları toplanmıyor',r.tip);ok(r.tip.Quantity==='number'&&r.tip.Amount==='number','ölçü sütunları ölçü kalıyor',r.tip);
  ok(!hata.length,'sayfa hatası yok',hata);await b.close();console.log(bad?bad+' HATA':'TAMAM');process.exit(bad?1:0)})();
