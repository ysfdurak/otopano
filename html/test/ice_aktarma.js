/* Ortak içe aktarma paketi (src/ice-aktarma.js, kaynağı ysfdurak.com/sablonlar/ice-aktarma): eski okuyucunun yanlış okuduğu dosyalar */
const {chromium}=require('playwright');const path=require('path');
const ok=(c,m)=>{if(!c){console.error('HATA:',m);process.exitCode=1}else console.log('ok',m)};
(async()=>{const b=await chromium.launch();const p=await (await b.newContext({locale:'tr-TR'})).newPage();
const e=[];p.on('pageerror',x=>e.push(x.message));
await p.goto('file://'+path.join(__dirname,'..','dist','Otopano.html'));
const oku=(ad,buffer)=>p.evaluate(async([ad,b])=>{const f=new File([Uint8Array.from(b)],ad);try{return (await readTables(f)).map(t=>({kolon:t.names,satir:t.data.length}))}catch(x){return {hata:x.message}}},[ad,[...buffer]]);
const u=s=>Buffer.from(s,'utf8');
let r=await oku('boru.csv',u('ürün;adet\n12" boru;5\n3" vana;6\n1" dirsek;7\n'));ok(r[0]&&r[0].kolon.join('|')==='ürün|adet','inç işaretli dosya iki sütun: '+JSON.stringify(r));
r=await oku('satirlar.csv',u('kod;not\nA;"iki\nsatır"\nB;"üç\nsatır"\nC;"bir\ndaha"\n'));ok(r[0]&&r[0].kolon.join('|')==='kod|not'&&r[0].satir===3,'hücre içinde satır sonu: '+JSON.stringify(r));
r=await oku('sep.csv',u('sep=,\nkod,ad\nA,1\nB,2\n'));ok(r[0]&&r[0].kolon.join('|')==='kod|ad'&&r[0].satir===2,'sep= bildirimi: '+JSON.stringify(r));
r=await oku('resim.csv',Buffer.from([137,80,78,71,0,0,0,1,0,2]));ok(r.hata&&/metin dosyası değil/.test(r.hata),'metin olmayan dosya söylenir: '+JSON.stringify(r));
await p.evaluate(()=>pasteText('kod\tadres\nA\tx, y, z\nB\tq, w, e',false));ok(await p.evaluate(()=>MODEL.tables.length===1&&MODEL.tables[0].names.length===2),'sekmeyle yapıştırma');
/* Bozuk dosya sessizce okunmaz (ortak kural K4; zor veri turu 27 Aralık 2026, excel-araclari-02). Metinler ShiftFlow'dakiyle aynı. */
const oku2=(ad,metin)=>p.evaluate(async([ad,m])=>{const f=new File([m],ad);try{return (await readTables(f)).map(t=>({kolon:t.names,satir:t.data.length,son:t.data.map(r=>r[r.length-1]),not:t.notes.map(n=>n.t)}))}catch(x){return {hata:x.message}}},[ad,metin]);
r=await oku2('fazla.csv','no,ad,adres,ulke\n1,Ali,Rua 12,Brazil\n2,Eda,Av. 5, Kat 2,Brazil\n3,Can,Hof 1,Germany\n4,Efe,Yol 3,France\n');
ok(r[0]&&r[0].kolon.join('|')==='no|ad|adres|ulke'&&r[0].satir===3&&r[0].son.join('|')==='Brazil|Germany|France','fazla alanlı satır sütunları kaydırmaz, "Sütun 5" eklenmez: '+JSON.stringify(r));
ok(r[0]&&r[0].not.includes('1 satırın alan sayısı başlıkla tutmuyor; ilk örnek: satır 3. Başlıkta 4 alan var, bu satırlarda daha fazla. Fazla alanın hangi sütuna ait olduğu bilinemediği için bu satırlar alınmadı: okunan 3, atlanan 1.'),'fazla alan uyarısı sayı ve satır numarasıyla (okunan + atlanan = 4 veri satırı): '+JSON.stringify(r[0]&&r[0].not));
r=await oku2('eksik.csv','a,b,c\n1,2,3\n4,5\n6,7,8\n9,10,11\n');
ok(r[0]&&r[0].satir===4&&r[0].not.includes('1 satırın alan sayısı başlıkla tutmuyor; ilk örnek: satır 3. Başlıkta 3 alan var, bu satırlarda daha az. Bu satırlar alındı, eksik alanlar satır sonunda boş bırakıldı.'),'eksik alan uyarısı: '+JSON.stringify(r));
r=await oku2('tirnak.csv','kod;ad\nA;bir\nB;"iki\nC;üç\nD;dört\n');
ok(r.hata&&/Satır 3: açılan tırnak kapanmamış; dosyanın kalanı tek hücre olarak okunurdu\. Tırnağı kapatıp ya da silip yeniden deneyin\./.test(r.hata),'kapanmamış tırnak satır numarasıyla: '+JSON.stringify(r));
r=await oku2('gecerli.csv','kod,not,adet\nA,"x, y",1\nB,"iki\nsatır",2\nC,"de ""ki""",3\nD,12" boru,4\nE,,\n');
ok(r[0]&&r[0].satir===5&&!r[0].not.some(t=>/alan sayısı/.test(t)),'geçerli dosyada uyarı yok: '+JSON.stringify(r));
r=await oku2('sonda.csv','a;b;c;\n1;2;3;\n4;5;6\n7;8;9\n');
ok(r[0]&&r[0].satir===3&&!r[0].not.some(t=>/alan sayısı/.test(t)),'sondaki boş alan fark sayılmaz: '+JSON.stringify(r));
ok(e.length===0,'sayfa hatası yok '+e.slice(0,2));
await b.close()})().catch(x=>{console.error(x);process.exit(1)});
