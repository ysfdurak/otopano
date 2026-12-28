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
ok(r[0]&&r[0].not.includes('1 satırın alan sayısı başlıkla tutmuyor; ilk örnek: satır 3. Başlıkta 4 alan var (1 satırda fazla, 0 satırda eksik). Sütunlar kaymasın diye bu satırlar alınmadı: okunan 3, atlanan 1. Bütün sütunların toplamı bu satırlar kadar eksiktir.'),'fazla alan uyarısı sayı ve satır numarasıyla (okunan + atlanan = 4 veri satırı): '+JSON.stringify(r[0]&&r[0].not));
r=await oku2('eksik.csv','a,b,c\n1,2,3\n4,5\n6,7,8\n9,10,11\n');
ok(r[0]&&r[0].satir===4&&r[0].not.includes('1 satırın alan sayısı başlıkla tutmuyor; ilk örnek: satır 3. Başlıkta 3 alan var, bu satırlarda daha az. Bu satırlar alındı, eksik alanlar satır sonunda boş bırakıldı.'),'eksik alan uyarısı: '+JSON.stringify(r));
r=await oku2('tirnak.csv','kod;ad\nA;bir\nB;"iki\nC;üç\nD;dört\n');
ok(r.hata&&/Satır 3: açılan tırnak kapanmamış; dosyanın kalanı tek hücre olarak okunurdu\. Tırnağı kapatıp ya da silip yeniden deneyin\./.test(r.hata),'kapanmamış tırnak satır numarasıyla: '+JSON.stringify(r));
r=await oku2('gecerli.csv','kod,not,adet\nA,"x, y",1\nB,"iki\nsatır",2\nC,"de ""ki""",3\nD,12" boru,4\nE,,\n');
ok(r[0]&&r[0].satir===5&&!r[0].not.some(t=>/alan sayısı/.test(t)),'geçerli dosyada uyarı yok: '+JSON.stringify(r));
r=await oku2('sonda.csv','a;b;c;\n1;2;3;\n4;5;6\n7;8;9\n');
ok(r[0]&&r[0].satir===3&&!r[0].not.some(t=>/alan sayısı/.test(t)),'sondaki boş alan fark sayılmaz: '+JSON.stringify(r));
/* İkinci tur (27 Aralık 2026). Satır sayıları ve satır numaraları elle sayıldı */
r=await oku2('fazla.csv','no,ad,adres,ulke\n1,Ali,Rua 12,Brazil\n2,Eda,Av. 5, Kat 2,Brazil\n3,Can,Hof 1,Germany\n');ok(r[0].not.includes('3: 2,Eda,Av. 5, Kat 2,Brazil'),'alınmayan satırın kendisi yazar: '+JSON.stringify(r[0].not));
r=await oku2('cogu.csv','no,ad,adres,ulke\n'+Array.from({length:10},(_,i)=>`${i+1},Ali,Rua ${i+1}${i<7?', Kat 2':''},Brazil`).join('\n')+'\n');
ok(r.hata&&r.hata.startsWith('Başlık satırı veriyle uyuşmuyor: 10 satırın 7 tanesinde başlıktakinden fazla alan var (başlıkta 4, satırlarda 5)'),'satırların çoğu fazla alanlıysa sütun kaymaz, nedeni yazar: '+JSON.stringify(r));
r=await oku2('tek.csv','no,ad\n1,Ali,Kaya\n');ok(r.hata&&/Başlık satırı veriyle uyuşmuyor/.test(r.hata),'tek veri satırı bozuksa sessizce boş dönmez: '+JSON.stringify(r));
/* alınmayan satır notu hata düzeyindedir: özet "Toplam eksik olabilir" uyarısını ondan yazar */
ok(await p.evaluate(async()=>{const t=(await readTables(new File(['no,ad,adres,ulke\n1,Ali,Rua 12,Brazil\n2,Eda,Av. 5, Kat 2,Brazil\n3,Can,Hof 1,Germany\n'],'x.csv')))[0];const n=t.notes.filter(x=>x.csv==='atlanan');return n.length===1&&n[0].err===true&&n[0].rows.length===1&&n[0].rows[0].no===3}),'alınmayan satır notu hata düzeyinde, satır saklı');
const temiz=x=>!x.hata&&x.every(t=>!t.not.some(n=>/alan|Alınmayan|okunurken/.test(n)));
const G='Tarih;Bölge;Tutar\n01.01.2026;İzmir;5\n02.01.2026;Ankara;6\n03.01.2026;Bursa;7\n';
r=await oku2('rapor.csv','Satış Raporu\n\n'+G+'Toplam;18\n\nHazırlayan: planlama\n');/* toplam satırı ve dip not okurken de satırdır (özet toplamı ayırır): 3 + 2 */ok(temiz(r)&&r.length===1&&r[0].satir===5&&r[0].kolon.join('|')==='Tarih|Bölge|Tutar','üstünde rapor adı, altında toplam ve dip not olan sağlam dosya uyarısız: '+JSON.stringify(r));
const S='Kod;Depo;Raf;Adet;Birim\nA1;D1;R1;5;kg\nA2;D1;R2;6;kg\nA3;D1;R2;6;kg\nA4;D1;R3;1;kg\n';
r=await oku2('iki.csv','Satış\n'+G+'\nStok\n'+S);ok(temiz(r)&&r.map(t=>t.satir).sort().join()==='3,4','genişliği farklı iki tablonun satırları tam, uyarı yok: '+JSON.stringify(r));
r=await oku2('iki2.csv','Satış\n'+G+'\nStok\n'+S.replace('A3;D1','A3;D;1'));
{const s=r.find(t=>t.kolon[0]==='Kod'),g=r.find(t=>t.kolon[0]==='Tarih');ok(s&&g&&s.satir===3&&g.satir===3&&s.not.some(n=>/^1 satırın .*ilk örnek: satır 11\. Başlıkta 5 alan/.test(n))&&!g.not.some(n=>/alan/.test(n)),'bozuk satır yalnız kendi tablosunda söylenir (satır 11): '+JSON.stringify(r))}
r=await oku2('bolum.csv','İzmir\nTarih;Tutar;Adet\n01.01.2026;5;1\n02.01.2026;6;2\n\nBursa\nTarih;Tutar;Adet\n01.01.2026;5;1\n02.01.2026;6;2\n');ok(temiz(r)&&r.length===1&&r[0].satir===4&&r[0].kolon.length===4,'aynı başlıklı parçalar Bölüm sütunuyla birleşir, uyarı yok: '+JSON.stringify(r));
ok(e.length===0,'sayfa hatası yok '+e.slice(0,2));
await b.close()})().catch(x=>{console.error(x);process.exit(1)});
