/* Büyük dosya okunurken yeni dosya, örnek ya da yapıştırılan tablo açılırsa geç biten eski dosya yenisine karışmaz; "Dosya ekle" ile gelen birleşir. */
const {chromium}=require('playwright');const path=require('path');
const URL='file://'+path.join(__dirname,'..','dist','Otopano.html');let bad=0;const ok=(c,t,x)=>{if(!c)bad++;console.log((c?'ok   ':'HATA ')+t+(c||x===undefined?'':' → '+JSON.stringify(x)))};
/* Adı "buyuk" ile başlayan dosyanın okunması 900 ms sürer: gerçek büyük dosyanın yaptığı, her makinede aynı */
const GECIK=()=>{const o=Blob.prototype.arrayBuffer;Blob.prototype.arrayBuffer=async function(){const b=await o.call(this);if(/^buyuk/.test(this.name||''))await new Promise(r=>setTimeout(r,900));return b}};
const csv=(name,t)=>({name,mimeType:'text/csv',buffer:Buffer.from('Tarih;Bölge;Tutar\n'+Array.from({length:30},(_,i)=>`2026-0${i%9+1}-05;B${i%3};${t}`).join('\n'))});
(async()=>{const b=await chromium.launch();
 const dene=async(ad,adim,bekle)=>{const p=await b.newPage({locale:'tr-TR'}),errs=[];p.on('pageerror',e=>errs.push(e.message));await p.addInitScript(GECIK);await p.goto(URL);await adim(p);await p.waitForTimeout(2200);
  const r=await p.evaluate(()=>({f:MODEL.tables.map(t=>t.file).sort(),t:(STATE.byName.get('Tutar')||{values:[]}).values.reduce((a,x)=>a+x,0)}));ok(!errs.length&&bekle(r),ad,{r,errs});await p.close()};
 const ver=(p,f)=>p.setInputFiles('#file',f);
 await dene('dosya sonra dosya: yalnız ikincisi, toplam 30',async p=>{await ver(p,csv('buyuk.csv',1000));await p.waitForTimeout(100);await ver(p,csv('kucuk.csv',1))},r=>r.f.join()==='kucuk.csv'&&r.t===30);
 await dene('dosya sonra örnek: yalnız örnek',async p=>{await ver(p,csv('buyuk.csv',1000));await p.waitForTimeout(100);await p.evaluate(()=>document.getElementById('sampleStock').click())},r=>r.f.length===1&&!/buyuk/.test(r.f[0]));
 await dene('dosya ekle: iki dosya birleşir, toplam 30.030',async p=>{await ver(p,csv('kucuk.csv',1));await p.waitForTimeout(700);await p.evaluate(()=>{appendNext=true});await ver(p,csv('buyuk.csv',1000))},r=>r.f.length===2&&r.t===30030);
 await dene('iki dosya birlikte seçilir: ikisi de gelir',async p=>{await ver(p,[csv('buyuk.csv',1000),csv('kucuk.csv',1)])},r=>r.f.length===2&&r.t===30030);
 await b.close();console.log(bad?bad+' HATA':'TAMAM');process.exit(bad?1:0)})();
