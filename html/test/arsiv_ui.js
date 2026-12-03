/* Küp arşivi arayüzü: demo 5 adım, rapor, analizler, açık tabloyu arşive yazma, yedek ve CSP (bypass yok: wasm CSP altında açılmalı) */
const {chromium}=require('playwright');const path=require('path');const S=(process.env.SCR||'/tmp')+'/';
const ok=(c,m)=>{if(!c){console.error('HATA:',m);process.exitCode=1}else console.log('ok',m)};
(async()=>{const b=await chromium.launch();const ctx=await b.newContext({viewport:{width:1366,height:900},locale:'tr-TR',acceptDownloads:true});const p=await ctx.newPage();
const e=[];p.on('pageerror',x=>e.push(x.message));p.on('console',m=>{if(m.type()==='error')e.push(m.text())});
await p.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));
await p.click('#arsDemo');await p.waitForSelector('#arsivPanel:not([hidden]) #arsNext');
ok(await p.locator('#modes button[data-m="arsiv"]').getAttribute('aria-selected')==='true','Küp arşivi sekmesi seçili');
for(let i=0;i<5;i++){await p.click('#arsNext');await p.waitForTimeout(150)}
const t=await p.locator('.ars-steps').innerText();
ok(/288 değer okundu: 288 yeni/.test(t.replace(/\./g,'')),'1. adım 288 yeni');
ok(/4 değişen/.test(t),'2. adım 4 değişen');
ok(/Tutuyor/.test(t)&&/tutuyor\./.test(t),'yıl karşılaştırması tutuyor');
ok(/96 kaynaktan kalkan/.test(t),'4. adım 96 kalkan');
ok(/Yalnız arşivde kalan yıllar: 2024/.test(t),'rapor 2024 arşivden');
ok(/yedeği alındı/.test(t),'yedek gösteriliyor');
await p.screenshot({path:S+'ars1.png',fullPage:false});
// analizler
const qs=p.locator('#arsivPanel .ars-q');const n=await qs.count();ok(n===5,'5 analiz');
for(let i=0;i<n;i++){await p.locator('#arsivPanel .ars-q').nth(i).locator('summary').click();await p.locator('#arsivPanel .ars-q').nth(i).locator('button').click();await p.waitForTimeout(80)}
const qrows=await p.locator('#arsivPanel .ars-q table tbody tr').count();ok(qrows>10,'analiz satırları '+qrows);
ok(await p.locator('#arsivPanel .ars-q p.finding').count()===0,'analizde hata yok');
const [d]=await Promise.all([p.waitForEvent('download'),p.locator('#arsivPanel button:has-text("Raporu Excel")').last().click()]);{const XLSX=require('../node_modules/@e965/xlsx');const wb=XLSX.read(require('fs').readFileSync(await d.path()));const r=XLSX.utils.sheet_to_json(wb.Sheets[wb.SheetNames[0]],{header:1});ok(r.length===149&&r[0].includes('Kaynak')&&r.some(x=>x.includes('Arşiv')),'rapor Excel: '+r.length+' satır, Kaynak sütunu');}
// kendi arşivim: örnek tabloyu iki kez yaz
await p.click('#arsivPanel .chip:has-text("Kendi arşivim")');await p.waitForSelector('#arsWrite');
await p.click('#arsWrite');await p.waitForTimeout(400);let s1=await p.locator('#arsivPanel [role=status]').innerText();console.log(' ',s1);ok(/yeni/.test(s1)&&!/yedek/i.test(s1)&&/toplanarak/.test(s1),'ilk yazım, yinelenen satırlar toplandı, yedek yok');
await p.click('#arsWrite');await p.waitForTimeout(400);let s2=await p.locator('#arsivPanel [role=status]').innerText();console.log(' ',s2);ok(/ 0 yeni, 0 değişen/.test(s2)&&/Önce yedek alındı/.test(s2),'ikinci yazım değişiklik yok, yedek alındı');
await p.reload();await p.click('#sample');await p.waitForSelector('#app:not([hidden])');await p.evaluate(()=>setMode('arsiv'));await p.click('#arsivPanel .chip:has-text("Kendi arşivim")');await p.waitForTimeout(400);
const st=await p.locator('#arsivPanel .ars-card').first().innerText();ok(/2 çalıştırma/.test(st),'yeniden açınca kalıcı (IndexedDB)');ok(/Yedekler \(1\)/.test(st),'1 yedek');
// İngilizce
await p.click('#app .langsw button[data-l="en"]');await p.waitForTimeout(300);const en=await p.locator('#arsivPanel').innerText();const leak=(en.match(/[çğıöşüÇĞİÖŞÜ][a-zçğıöşü]*/g)||[]);console.log('  EN örnek',en.slice(0,160).replace(/\n/g,' / '));ok(/Cube archive/.test(en)&&/Your archive/.test(en),'İngilizce metinler');
await p.setViewportSize({width:390,height:800});await p.waitForTimeout(200);ok(await p.evaluate(()=>document.documentElement.scrollWidth<=innerWidth+1),'390 px yatay taşma yok');
await p.screenshot({path:S+'ars2.png'});
ok(e.length===0,'konsol/sayfa hatası yok '+JSON.stringify(e));
await b.close()})().catch(x=>{console.error(x);process.exit(1)});
