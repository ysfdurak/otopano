/* Portföy denetimi OTO-03, OTO-06 (24 Aralık 2026): DÜŞEYARA'nın getirdiği tarih 45.823 gibi sayı görünüyordu; aylık grafikte
   1.028.137 ile 1.147.155 "1 Mn" ve "1,1 Mn", üç ayrı ay "1,3 Mn" yazıyordu. Türdeş: arşiv deposu dolunca yazma sessizce başarılı sayılıyordu. */
const {chromium}=require('playwright');const path=require('path');let bad=0;
const ok=(c,t,x)=>{if(!c)bad++;console.log((c?'ok   ':'HATA ')+t+(c?'':' → '+JSON.stringify(x)))};
const AY=[1312400,1298350,1184220,1243900,1286700,1271200,1318900,1334600,1205300,1112480,1028137,1147155];
(async()=>{const b=await chromium.launch(process.env.CHROME?{executablePath:process.env.CHROME}:{});
 for(const dil of ['tr-TR','en-US']){const p=await b.newPage({locale:dil,viewport:{width:1350,height:900}});const e=[];p.on('pageerror',x=>e.push(x.message));
  await p.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));
  await p.evaluate(AY=>openRows('aylik',[['Tarih','Bölge','Tutar'],...AY.flatMap((v,i)=>[[`2025-${String(i+1).padStart(2,'0')}-01`,'Ege',v-400000],[`2025-${String(i+1).padStart(2,'0')}-01`,'Marmara',400000]])]),AY);
  const fx=await p.evaluate(()=>{setMode('fx');const w=getWS(MODEL.active),g=MODEL.active,p={x:'Bölge',g,lk:'Bölge',ret:'Tarih'};
   const b=compute({id:'lookup',p},w),col=addCalc(w,{id:'lookup',p}),hucre=cellFor(col.values[0],col);FXS.p=p;
   return {onizleme:fxPreview(w,{fields:[]},b).querySelector('td.new').textContent,asil:fxShowCell(wsOf(w,'Tarih').values[0],wsOf(w,'Tarih')),hucre,bicim:xlDate(),sayi:compute({id:'lookup',p:{...p,ret:'Tutar'}},w).numFmt||''}});
  ok(fx.onizleme===fx.asil,`${dil}: önizleme tarih gösteriyor (${fx.onizleme})`,fx);
  ok(fx.hucre.z===fx.bicim&&fx.hucre.t==='n',`${dil}: Excel hücresi tarih biçimli`,fx.hucre);
  ok(fx.sayi==='',`${dil}: sayı sütunu biçimsiz kalıyor`,fx.sayi);
  await p.evaluate(()=>setMode('ozet'));await p.waitForTimeout(300);
  const et=await p.$$eval('svg.oz-svg text.oz-pl, svg.oz-svg circle.oz-sd + text.oz-lb',x=>x.map(t=>t.textContent));
  ok(et.length>=6&&new Set(et).size===et.length,`${dil}: aylık grafikte farklı aylar farklı yazılıyor`,et);
  const kart=await p.evaluate(()=>ozModel().cards[0].v);ok(et.includes(kart),`${dil}: kart ile grafik etiketi aynı (${kart})`,{kart,et});
  await p.evaluate(()=>openRows('uzak',[['Tarih','Tutar'],...[1,2,3,4,5,6].map(i=>[`2025-0${i}-01`,i*1100000])]));await p.evaluate(()=>setMode('ozet'));await p.waitForTimeout(200);
  const uz=await p.evaluate(()=>ozModel().cards[0].v);ok(/^6[.,]6/.test(uz)&&!/^6[.,]60/.test(uz),`${dil}: ayırt edilen değerde tek ondalık yeter (${uz})`,uz);
  const ars=await p.evaluate(async()=>{const put=IDBObjectStore.prototype.put;IDBObjectStore.prototype.put=function(...a){const r=put.apply(this,a),t=this.transaction;setTimeout(()=>{},0);r.addEventListener('success',()=>t.abort());return r};
   try{return await Promise.race([arsKv('set','deneme',new Uint8Array(8)).then(()=>'yazıldı sanıldı',()=>'hata söylendi'),new Promise(o=>setTimeout(()=>o('hiç dönmedi'),1500))])}finally{IDBObjectStore.prototype.put=put}});
  ok(ars==='hata söylendi',`${dil}: arşiv yazılamazsa söylenir`,ars);
  ok(!e.length,`${dil}: sayfa hatası yok`,e);await p.close()}
 await b.close();console.log(bad?bad+' HATA':'TAMAM');process.exit(bad?1:0)})();
