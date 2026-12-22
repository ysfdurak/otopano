/* Hoyrat deneme: absürt dosyalar ve rastgele tablolar. Çökme, sayfa hatası, sonsuz bekleme ve veri kaybı aranır. Tohum sabittir. */
const {chromium}=require('playwright');const path=require('path');
const URL='file://'+path.join(__dirname,'..','dist','Otopano.html');let bad=0;const ok=(c,t,x)=>{if(!c)bad++;console.log((c?'ok   ':'HATA ')+t+(c||x===undefined?'':' → '+JSON.stringify(x)))};
(async()=>{const b=await chromium.launch(),p=await (await b.newContext({locale:'tr-TR',viewport:{width:1200,height:800}})).newPage(),errs=[];
 p.on('pageerror',e=>errs.push(e.message));p.on('console',m=>m.type()==='error'&&errs.push(m.text()));await p.goto(URL);
 const R=async(ad,rows)=>{errs.length=0;const r=await p.evaluate(({ad,rows})=>{const t=performance.now();const o=openRows(ad,rows);if(!o)return {o,err:!document.querySelector('#error').hidden};['pano','ozet','check','match','fx','tools','compare'].forEach(m=>setMode(m));setMode('ozet');let x=null;try{ozxBuild();x=1}catch(e){x=String(e)}return {o,n:STATE.N,ms:performance.now()-t,x,txt:document.querySelector('#ozetPanel').innerText,nan:/NaN|undefined|Infinity|\[object/.test(document.querySelector('#ozetPanel').innerText)}},{ad,rows});return {...r,errs:errs.slice()}};
 const chk=(r,t,izin)=>ok(!r.errs.length&&(r.o?!r.nan&&r.x===1&&r.ms<8000:izin!==false),t,{...r,txt:undefined});
 const L='x'.repeat(5000);
 chk(await R('tek hücre',[['a']]),'tek hücre: anlaşılır uyarı');chk(await R('yalnız başlık',[['Tarih','Tutar']]),'yalnız başlık');
 chk(await R('uzun',[['Ad',L],[L,1],['b',2],['c',3]]),'5.000 harflik ad ve değer');
 chk(await R('aynı adlar',[['A','A','A'],[1,2,3],[4,5,6],[7,8,9]]),'aynı adlı sütunlar');
 chk(await R('html',[['<img src=x onerror=alert(1)>','Tutar'],['<script>x</script>',5],['=1+1',7]]),'HTML ve formül metni');
 chk(await R('300 sütun',[Array.from({length:300},(_,i)=>'S'+i),...Array.from({length:30},(_,r)=>Array.from({length:300},(_,i)=>r*i))]),'300 sütun');
 chk(await R('yalnız boş',[['Ocak','Şubat','Mart'],['','',''],[null,null,null],['-','-','-']]),'boş dönemler');
 chk(await R('sıfırlar',[['Ürün','Ocak','Şubat','Mart'],['a',0,0,0],['b',0,0,0]]),'hepsi sıfır');
 chk(await R('eksi',[['Ürün','Ocak','Şubat','Mart','Nisan','Mayıs','Haziran','Temmuz'],['a',-5,-9,3,0,-7,-2,-1],['b',4,5,-6,7,8,-9,1]]),'eksi değerler');
 chk(await R('tek dönem',[['Tarih','Tutar'],['01.01.2026',5],['01.01.2026',6]]),'tek dönem');
 chk(await R('uç tarih',[['Tarih','Tutar'],['01.01.1900',5],['31.12.2099',6],['05.05.2026',7]]),'uç tarihler');
 /* Kod sütununda rastgele boşluk varsa üstteki kod alta yazılmamalı */
 let r=await R('eksik kod',[['Kod','Ad','Adet'],...Array.from({length:40},(_,i)=>[i%3===1?'':'K'+(100+i),'Ürün '+i,i])]);ok(await p.evaluate(()=>STATE.byName.get('Kod').missing)===13,'eksik kodlar uydurulmuyor');
 /* Rastgele uzun tablolar: toplam korunur */
 let s=20261222;const rnd=()=>{s=(s*1664525+1013904223)>>>0;return s/4294967296};
 for(let k=0;k<25;k++){const n=5+Math.floor(rnd()*200),rows=[['Tarih','Şube','Ürün','Tutar','Oran']];let t=0;for(let i=0;i<n;i++){const v=Math.round(rnd()*1000);t+=v;const d=new Date(Date.UTC(2025,0,1)+Math.floor(rnd()*600)*864e5).toISOString().slice(0,10);rows.push([d,'Ş'+Math.floor(rnd()*4),'Ü'+Math.floor(rnd()*30),v,Math.round(rnd()*100)/100])}
  r=await R('r'+k,rows);const g=await p.evaluate(()=>STATE.byName.get('Tutar').values.reduce((a,x)=>a+x,0));if(r.errs.length||r.nan||r.x!==1||g!==t||r.n!==n)ok(false,'rastgele '+k,{n,rn:r.n,t,g,errs:r.errs,x:r.x})}ok(true,'25 rastgele tablo bitti');
 /* Aynı veri iki biçimde: uzun ve yan yana → aynı özet */
 for(let k=0;k<10;k++){const ay=['Ocak','Şubat','Mart','Nisan','Mayıs','Haziran','Temmuz','Ağustos'],W=[['2026'],['Bölge','Ürün',...ay]],U=[['Bölge','Ürün','Dönem','Değer']];['A','B','C'].forEach(x=>['m','n'].forEach(y=>{const v=ay.map(()=>1+Math.round(rnd()*500));W.push([x,y,...v]);v.forEach((q,i)=>U.push([x,y,`2026-0${i+1}-01`,q]))}));
  const f=()=>p.evaluate(()=>{const m=ozModel();return JSON.stringify([m.period,m.headV,m.lead.map(x=>Array.isArray(x)?x[0]:x.v).join(''),m.alerts.map(a=>a.k+a.t+a.v)])});await R('w'+k+' 2026',W);const a=await f();await R('u'+k,U);const c=await f();if(a!==c)ok(false,'yan yana = uzun '+k,[a,c])}ok(true,'yan yana ve uzun biçim aynı özeti veriyor (10 deneme)');
 await b.close();console.log(bad?bad+' HATA':'TAMAM');process.exit(bad?1:0)})();
