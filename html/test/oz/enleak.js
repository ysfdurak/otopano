/* İngilizce arayüzde, İngilizce veriyle: ekranda Türkçe kalan metinleri bulur (her sekme) */
const {chromium}=require('playwright');const path=require('path');
const f=process.argv[2]||path.join(__dirname,'messy','dirty_cafe_sales.csv');
(async()=>{const b=await chromium.launch();const ctx=await b.newContext({viewport:{width:1350,height:900},locale:'en-US'});const page=await ctx.newPage();
await page.goto('file://'+path.join(__dirname,'..','..','dist','Otopano.html'));
await page.setInputFiles('#file',f);await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(900);
const TRW=/[ğışçöüĞİŞÇÖÜ]|\b(ve|ile|göre|toplam|ortalama|satır|sütun|dönem|kayıt|tarih|seç|değer|tüm|yok|bazında|olarak|için|daha|veya|eksik|boş|dolu|grafik|pano|özet|aylık|haftalık|yıllık)\b/i;
const modes=['pano','ozet','rep','analiz','fx','match','tools','scen'];const out={};
for(const m of modes){try{await page.evaluate(m=>setMode(m),m);await page.waitForTimeout(700)}catch(e){out[m]=['setMode hata '+e.message];continue}
  out[m]=await page.evaluate(re=>{const R=new RegExp(re.src,re.fl);const seen=new Set(),res=[];const w=document.createTreeWalker(document.body,NodeFilter.SHOW_TEXT);let n;
    while(n=w.nextNode()){const el=n.parentElement;if(!el||el.closest('script,style,[hidden],option'))continue;const r=el.getBoundingClientRect();if(!r.width||!r.height)continue;
      const st=getComputedStyle(el);if(st.visibility==='hidden'||st.display==='none')continue;const t=n.textContent.trim();if(!t||seen.has(t))continue;seen.add(t);if(R.test(t))res.push(t.slice(0,90))}
    ['title','placeholder','aria-label'].forEach(a=>document.querySelectorAll('['+a+']').forEach(e=>{const t=e.getAttribute(a);if(t&&!seen.has(t)&&R.test(t)&&e.getBoundingClientRect().width){seen.add(t);res.push('@'+a+': '+t.slice(0,90))}}));
    return res},{src:TRW.source,fl:TRW.flags})}
for(const [m,l] of Object.entries(out)) console.log('==',m,l.length,'\n  '+l.join('\n  '));
await b.close()})();
