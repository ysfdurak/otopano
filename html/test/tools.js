const {chromium}=require('playwright');const path=require('path');const fs=require('fs');
const FXD=path.join(__dirname,'fx2'),SHOT=path.join(__dirname,'shots');
(async()=>{
 const b=await chromium.launch();const ctx=await b.newContext({viewport:{width:1440,height:950},locale:'tr-TR',acceptDownloads:true});const page=await ctx.newPage().then(async p=>{await p.addInitScript(()=>{window.OTO_TEST_PANO=1});return p});
 const errs=[],net=[];page.on('pageerror',e=>errs.push(e.message));page.on('console',m=>{if(m.type()==='error')errs.push(m.text())});page.on('request',r=>{if(!/^(file|data|blob):/.test(r.url()))net.push(r.url())});
 await page.goto('file://'+path.join(__dirname,'..','dist','Otopano.html')+'#tumformuller');
 // VBA ile ayni sonuclar
 const vba=fs.existsSync(process.env.SCR+"/ar.txt")?fs.readFileSync(process.env.SCR+"/ar.txt","latin1"):"";
 const par=await page.evaluate(()=>({email1:extractEmail("Ali <ali.veli+1@firma.com.tr>, tel"),email2:extractEmail("yok @ burada"),url:extractUrl("bak https://a.com/x?y=1, sonra"),www:extractUrl("site www.b.org."),tel1:extractPhone("Tel: 0532 123 45 67 ara"),tel2:extractPhone("+90 (532) 123-45-67"),tel3:extractPhone("no 12"),between:betweenMarks("Kod (A12) son","(",")"),mask1:maskText("ali@firma.com"),mask2:maskText("12345678901"),mask3:maskText("ab"),moji:fixMojibake("KadÄ±kÃ¶y Ä°ÅŸ Ã§Ä±kÄ±ÅŸÄ± ÄŸ Ãœ"),w1:numberWordsTr(1234),w2:numberWordsTr(1000),w3:numberWordsTr(2005.5),w4:numberWordsTr(100),w5:numberWordsTr(1000000),w6:numberWordsTr(0),w7:numberWordsTr(-115),num:extractNumber("Fiyat 1.234,50 TL")}));
 const vb=fs.readFileSync(process.env.SCR+'/ar.txt','utf8');
 let pb=0;Object.entries(par).forEach(([k,v])=>{const m=vb.match(new RegExp('^V\\|'+k+'\\|(.*)$','m'));if(m&&String(v)!==m[1]){pb++;console.log('PARITE',k,JSON.stringify(v),JSON.stringify(m[1]))}});
 console.log('parite farki',pb,'moji',par.moji,'num',par.num);
 await page.setInputFiles('#file',['satislar','urunler','sehirler','denetim'].map(n=>path.join(FXD,n+'.xlsx')));await page.waitForSelector('#app:not([hidden])');await page.waitForTimeout(500);
 await page.evaluate(()=>{STATE.ix.asked=true;ixSave()});
 const groups=await page.evaluate(()=>groupsOn().map(g=>[g,getWS(g).label,getWS(g).cols.map(c=>c.name+':'+c.type)]));console.log(JSON.stringify(groups));
 await page.evaluate(()=>{MODEL.active=groupsOn().find(g=>getWS(g).label.includes('satislar'));activate()});await page.waitForTimeout(300);
 // Formuller
 const res=await page.evaluate(()=>{
   const w=getWS(MODEL.active),ug=groupsOn().find(g=>getWS(g).label.includes('urunler'));
   const add=(id,p,o)=>addCalc(w,{id,p},o||{});
   const made=[
    add('clean',{x:'Not'}),add('substitute',{x:'Not',a:'kalem',b:'KALEM'}),add('padzero',{x:'Adet',n:'5'}),add('countself',{x:'Şehir'}),
    add('bands',{x:'Adet',rule:'8:Yüksek;4:Orta;0:Düşük'}),add('exact',{x:'Tutar',y:'Eski Tutar'}),
    add('quarter',{x:'Tarih'}),add('week',{x:'Tarih'}),add('weekday',{x:'Tarih'}),add('eomonth',{x:'Tarih'}),add('edate',{x:'Tarih',n:'2'}),add('edate',{x:'Tarih',n:'-13'}),add('networkdays',{x:'Tarih',y:'Bitiş'}),
    add('abs',{x:'Tutar'}),add('int',{x:'Tutar'}),add('roundup',{x:'Tutar',n:'1'}),add('rounddown',{x:'Tutar',n:'1'}),add('mod',{x:'Adet',n:'3'}),add('pctadd',{x:'Tutar',n:'20'}),add('pctadd',{x:'Tutar',n:'-12,5'},{out:'Hesap B'}),
    add('email',{x:'Not'}),add('mask',{x:'Not'}),add('words',{x:'Adet',unit:'TL'}),add('between',{x:'Not',a:'M',b:'k'}),add('filldown',{x:'Not'}),add('firstnum',{x:'Not'}),
    add('xlookup',{x:'Ürün Kodu',g:ug,lk:'Kod',ret:'Ad',fb:'yok'}),
    add('arith',{x:'Tutar',op:'*',y:'Adet'}),add('arith',{x:'Tutar',op:'/',y:'Adet'}),add('rowcalc',{fn:'SUM',x:'Tutar',y:'Eski Tutar',z:'Adet'}),add('rowcalc',{fn:'AVERAGE',x:'Tutar',y:'Eski Tutar'}),add('rowcalc',{fn:'MAX',x:'Tutar',y:'Eski Tutar'}),
    add('sqrt',{x:'Tutar'}),add('power',{x:'Adet',n:'3'}),add('ceiling',{x:'Tutar',n:'50'}),add('floorm',{x:'Tutar',n:'50'}),
    add('find',{x:'Not',a:' '}),add('before',{x:'Not',a:' '}),add('after',{x:'Not',a:' '}),add('firstword',{x:'Not'}),add('lastword',{x:'Not'}),add('wordcount',{x:'Not'}),
    add('isblank',{x:'Not'}),add('isnum',{x:'Adet'}),add('betweenv',{x:'Adet',a:'3',b:'7',yes:'İç',no:'Dış'}),add('mapvals',{x:'Şehir',rule:'İstanbul:Marmara;Izmir:Ege',other:'Diğer'}),
    add('monthname',{x:'Tarih'}),add('dayname',{x:'Tarih'}),add('yearmonth',{x:'Tarih'}),add('workday',{x:'Tarih',n:'5'}),add('workday',{x:'Tarih',n:'-3'}),add('age',{x:'Tarih'}),
    add('fxrate',{x:'Tutar',n:'32,5'}),add('vatout',{x:'Tutar',n:'20'}),add('vatadd',{x:'Tutar',n:'20'}),add('pmt',{x:'Tutar',rate:'3',n:'12'})
   ];
   ['MEDIAN','STDEV','SUBTOTAL','MODE','VAR','QUARTILE1','QUARTILE3'].forEach(fn=>{w.summary.push({col:'Tutar',fn,label:fn});});
   recomputeAll();
   const exp={};
   CURS=null;
   made.forEach(c=>{
     const sh=colSheet(w,c);(exp[sh]=exp[sh]||[]).push({col:idxOf(w,c),name:c.name,valueOnly:!!c.build.valueOnly,xlk:c.spec.id==='xlookup',values:c.values.map(v=>isErr(v)?'#':v)});
   });
   return {exp,sums:w.summary.map(z=>[z.fn,summaryValue(w,wsOf(w,z.col),z.fn)]),sample:made.map(c=>[c.name,c.build.valueOnly?'-':formulaTr(formulaIn(w,c,2)),fxShowCell(c.values[0],c)])};
 });
 res.sample.forEach(x=>console.log(' ',x.join(' | ')));
 console.log('toplam satirlari',JSON.stringify(res.sums));
 fs.writeFileSync(path.join(__dirname,'tools_exp.json'),JSON.stringify(res));
 await page.evaluate(()=>setMode('fx'));await page.waitForTimeout(250);
 const [d1]=await Promise.all([page.waitForEvent('download'),page.click('#fxPanel button:has-text("Excel\'e aktar")')]);await d1.saveAs(path.join(__dirname,'tools_out.xlsx'));
 await page.screenshot({path:SHOT+'/tools_fx.png',fullPage:false});
 const groupsFx=await page.evaluate(()=>[...new Set(Object.values(FX).map(f=>f.group))]);console.log(groupsFx,await page.evaluate(()=>Object.keys(FX).length));
 // Araclar
 await page.evaluate(()=>setMode('tools'));await page.waitForTimeout(250);
 const relTxt=await page.locator('.toolbody tbody tr').allInnerTexts();console.log('iliski',relTxt.map(t=>t.replace(/\s+/g,' ')));
 await page.screenshot({path:SHOT+'/tools_rel.png'});
 const idx=relTxt.findIndex(t=>/Ürün Kodu/.test(t)&&/Kod/.test(t)&&/urunler/.test(t));
 await page.click(`.toolbody tbody tr >> nth=${idx} >> button`);await page.waitForTimeout(150);
 await page.check('.toolbody label:has-text("Kategori") input');await page.click('.toolbody button:has-text("Sütunları getir")');await page.waitForTimeout(250);
 console.log('getir',await page.locator('#toolPanel .fxnote').first().innerText());
 const rcheck=await page.evaluate(()=>{const w=getWS(MODEL.active),c=wsOf(w,'Kategori');return [c.values.slice(0,4),c.build.formula(2)]});console.log(JSON.stringify(rcheck));
 // Sehir iliskisi: Izmir farki
 const rel2=await page.evaluate(()=>findRelations(getWS(MODEL.active)).map(r=>[r.key,r.label,r.list,+r.exact.toFixed(3),+r.loose.toFixed(3),r.listUnique,r.many]));console.log(JSON.stringify(rel2));
 const t=async n=>{await page.click(`.toolnav button:has-text("${n}")`);await page.waitForTimeout(120)};
 await t('Benzersiz liste');await page.selectOption('.toolbody select','Şehir');await page.waitForTimeout(80);await page.click('.toolbody button:has-text("Listeyi çıkar")');await page.waitForTimeout(120);console.log('benzersiz',(await page.locator('.toolres').innerText()).replace(/\n/g,' ').slice(0,200));
 await t('Yinelenen değerler');await page.selectOption('.toolbody select','Ürün Kodu');await page.waitForTimeout(80);await page.click('.toolbody button:has-text("Yinelenenleri bul")');await page.waitForTimeout(120);console.log('yinelenen',(await page.locator('.toolres .finding').first().innerText()));
 await t('İki listeyi karşılaştır');
 const gu=await page.evaluate(()=>groupsOn().find(g=>getWS(g).label.includes('sehirler')));await page.selectOption('.toolbody select >> nth=0','Şehir');await page.waitForTimeout(80);await page.selectOption('.toolbody select >> nth=1',gu);await page.waitForTimeout(80);await page.selectOption('.toolbody select >> nth=2','Şehir');await page.waitForTimeout(80);await page.click('.toolbody button:has-text("Karşılaştır")');await page.waitForTimeout(120);console.log('karsilastir',(await page.locator('.toolres').innerText()).replace(/\n/g,' ').slice(0,260));
 await t('Değere göre sayfalara böl');await page.selectOption('.toolbody select','Ürün Kodu');await page.waitForTimeout(80);
 const [d2]=await Promise.all([page.waitForEvent('download'),page.click('.toolbody button:has-text("Bölüp indir")')]);await d2.saveAs(path.join(__dirname,'split_out.xlsx'));await page.waitForTimeout(100);console.log('bol',d2.suggestedFilename(),await page.locator('#toolPanel .fxnote').innerText());
 await t('Veri profili');console.log('profil',(await page.locator('.toolres tbody tr').first().innerText()).replace(/\s+/g,' '),await page.locator('.toolres tbody tr').count());
 await t('Formül denetimi');await page.screenshot({path:SHOT+'/tools_audit.png'});console.log('denetim',await page.locator('.toolbody > p.finding').innerText(),(await page.locator('.toolres tbody tr').allInnerTexts()).map(x=>x.replace(/\s+/g,' ')));
 await t('Tarih aralığı oluştur');await page.fill('.toolbody input >> nth=0','30.01.2024');await page.fill('.toolbody input >> nth=1','05.02.2024');await page.fill('.toolbody input >> nth=2','2');await page.locator('.toolbody input >> nth=2').blur();await page.click('.toolbody button:has-text("Oluştur")');await page.waitForTimeout(150);console.log('tarih',(await page.locator('.toolres tbody').innerText()).replace(/\s+/g,' '));
 await page.click('.toolres button:has-text("Yeni tablo olarak ekle")');await page.waitForTimeout(400);console.log('yeni tablo',await page.locator('#toolPanel .fxnote').innerText(),await page.evaluate(()=>[STATE.fileName,STATE.N,STATE.columns.map(c=>c.name+':'+c.type)]));
 await page.evaluate(()=>{MODEL.active=groupsOn().find(g=>getWS(g).label.includes('satislar'));activate()});await page.waitForTimeout(200);
 await t('Pivotu aç');await page.click('.toolbody button:has-text("Aç")');await page.waitForTimeout(150);console.log('uzun',(await page.locator('.toolres .finding').first().innerText()),(await page.locator('.toolres tbody tr').first().innerText()).replace(/\s+/g,' '));
 // Panoda iliski sutunu
 await page.click('#modes button[data-m="pano"]');await page.waitForTimeout(400);console.log('pano kolon',await page.evaluate(()=>STATE.columns.filter(c=>c.name==='Kategori'||c.name==='Ad').map(c=>c.name+':'+c.type+':'+c.uniq)));
 // Mobil
 await page.setViewportSize({width:390,height:800});await page.waitForTimeout(300);
 const over=async()=>page.evaluate(()=>{const W=document.documentElement.clientWidth;return [document.documentElement.scrollWidth,W,[...document.querySelectorAll('body *')].filter(e=>{const r=e.getBoundingClientRect();return r.width>0&&r.right>W+1&&!e.closest('.tw,.heatwrap,.gallist,#modes')}).slice(0,6).map(e=>e.tagName+'#'+e.id+'.'+e.className)]});
 console.log('mobil pano',JSON.stringify(await over()));
 await page.evaluate(()=>setMode('tools')).catch(()=>{});await page.waitForTimeout(200);console.log('mobil arac',JSON.stringify(await over()));await page.screenshot({path:SHOT+'/m_tools.png'});
 await page.click('#modes button[data-m="pano"]');await page.waitForTimeout(250);
 await page.click('#askBar button:has-text("Tüm grafikler")');await page.waitForTimeout(250);console.log('mobil liste',JSON.stringify(await over()));await page.screenshot({path:SHOT+'/m_gal.png'});
 await page.click('#askBar button:has-text("Listeyi kapat")');await page.evaluate(()=>{const d=document.querySelector('#panoTools .panoset');if(d&&!d.open)d.open=true});await page.click('#panoTools button:has-text("Etkileşimler")');await page.waitForTimeout(250);console.log('mobil ix',JSON.stringify(await over()));await page.locator('#ixBar').scrollIntoViewIfNeeded();await page.screenshot({path:SHOT+'/m_ix.png'});
 console.log('HATALAR',errs,'AG',net);
 await b.close();
})().catch(e=>{console.error(e);process.exit(1)});
