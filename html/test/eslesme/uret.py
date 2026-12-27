"""Eşleşme kontrolünün ortak sınama durumları: durumlar.json. Tarayıcı (html/test/eslesme.js) ve eklenti
(excel/test/ar/eslesme.py) aynı dosyayı okur; beklenen sonuç programdan değil, durumun kuruluşundan gelir.
Hücre: sayı, "metin" ya da {"d":"2026-08-06"} (gerçek tarih hücresi). Çalıştırma: python3 html/test/eslesme/uret.py"""
import json,random,datetime as dt,pathlib
rnd=random.Random(26)
D=[]
def ekle(ad,anahtar,liste,cift,neden,guvenli,taraf,yok=(),ayrinti=None):
    D.append(dict(ad=ad,anahtar=anahtar,liste=liste,neden=neden,guvenli=guvenli,taraf=taraf,cift=[list(x) for x in cift],yok=list(yok),**({'ayrinti':ayrinti} if ayrinti else {})))
# 13 haneli barkodlar; ilk üçü tarayıcıda yazıya çevrilirken bozulan sayılar (26 Aralık 2026)
bk=[8690696831125,8690438248859,8690931427111]+[8690000000000+rnd.randrange(10**9) for _ in range(37)]
dolgu=[8691000000000+i for i in range(20)]
ekle('barkod: tabloda metin ve sonda boşluk, listede sayı',[f'{x} ' for x in bk],bk+dolgu,[(f'{x} ',str(x)) for x in bk],'Sayı metin olarak kayıtlı',True,'tablo')
ekle('barkod: tabloda sayı, listede metin ve sonda boşluk',bk,[f'{x} ' for x in bk+dolgu],[(str(x),f'{x} ') for x in bk],'Sayı metin olarak kayıtlı',True,'liste')
ekle('barkod: tabloda metin ve görünmez boşluk, listede sayı',[f'{x}\u00a0' for x in bk],bk+dolgu,[(f'{x}\u00a0',str(x)) for x in bk],'Sayı metin olarak kayıtlı',True,'tablo')
kod=[rnd.randrange(10**5,10**9) for _ in range(40)]
ekle('baştaki sıfır: tabloda sayı, listede sıfırla başlayan metin',kod,[f'{x:013d}' for x in kod]+[f'{x:013d}' for x in dolgu],[(str(x),f'{x:013d}') for x in kod],'Baştaki sıfır eksik',True,'tablo')
ekle('baştaki sıfır: tabloda sıfırsız metin, listede sıfırlı metin',[str(x) for x in kod],[f'{x:013d}' for x in kod],[(str(x),f'{x:013d}') for x in kod],'Baştaki sıfır eksik',True,'tablo')
ekle('baştaki sıfır: tabloda sıfırlı metin, listede sıfırsız metin',[f'{x:010d}' for x in kod],[str(x) for x in kod],[(f'{x:010d}',str(x)) for x in kod],'Baştaki sıfır eksik',True,'liste')
ekle('baştaki sıfır: listede iki aday (0123 ve 00123)',['123'],['0123','00123','04567'],[('123','0123')],'Baştaki sıfır eksik',False,'tablo')
ekle('baştaki sıfır: listede iki aday, ikincisi tek',['4567'],['0123','00123','04567'],[('4567','04567')],'Baştaki sıfır eksik',True,'tablo')
gun=sorted({dt.date(2026,rnd.randrange(1,13),rnd.randrange(1,10)) for _ in range(60)})[:30]
uzun=lambda d:d.strftime('%d.%m.%Y'); kisa=lambda d:f'{d.day}.{d.month}.{d.year}'; yarim=lambda d:f'{d.day}.{d.month:02d}.{d.year}'; ger=lambda d:{'d':d.isoformat()}
fark=[d for d in gun if kisa(d)!=uzun(d)]
ekle('tarih: 1.1.2026 ile 01.01.2026, ikisi de metin',[kisa(d) for d in gun],[uzun(d) for d in gun],[(kisa(d),uzun(d)) for d in fark],'Tarih farklı yazılmış',True,'tablo')
ekle('tarih: 1.01.2026 ile 01.01.2026, ikisi de metin',[yarim(d) for d in gun],[uzun(d) for d in gun],[(yarim(d),uzun(d)) for d in gun if yarim(d)!=uzun(d)],'Tarih farklı yazılmış',True,'tablo')
ekle('tarih: tabloda 01.01.2026 metin, listede gerçek tarih',[uzun(d) for d in gun],[ger(d) for d in gun],[(uzun(d),uzun(d)) for d in gun],'Tarih farklı yazılmış',True,'tablo')
ekle('tarih: tabloda 1.1.2026 metin, listede gerçek tarih',[kisa(d) for d in gun],[ger(d) for d in gun],[(kisa(d),uzun(d)) for d in gun],'Tarih farklı yazılmış',True,'tablo')
ekle('tarih: tabloda gerçek tarih, listede 1.1.2026 metin',[ger(d) for d in gun],[kisa(d) for d in gun],[(uzun(d),kisa(d)) for d in gun],'Tarih farklı yazılmış',True,'liste')
ekle('tarih: tabloda 2026-01-01 ve 1.1.26 metin, listede gerçek tarih',[d.isoformat() for d in gun[:15]]+[f'{d.day}.{d.month}.{d.year%100}' for d in gun[15:]],[ger(d) for d in gun],[(d.isoformat(),uzun(d)) for d in gun[:15]]+[(f'{d.day}.{d.month}.{d.year%100}',uzun(d)) for d in gun[15:]],'Tarih farklı yazılmış',True,'tablo')
# Eğik çizgi: gün mü ay mı belli değil (ikisi de 12'den küçük, sütunda ipucu yok) → öneri var ama güvenli değil
bel=[d for d in gun if d.day!=d.month][:12]
ekle('tarih: 3/4/2026 belirsiz, listede gerçek tarih',[f'{d.day}/{d.month}/{d.year}' for d in bel],[ger(d) for d in gun],[(f'{d.day}/{d.month}/{d.year}',uzun(d)) for d in bel],'Tarih farklı yazılmış',False,'tablo')
# Sütunda ay/gün sırasını gösteren değer var (8/25/2026): hepsi ay/gün okunur
abd=[dt.date(2026,8,25)]+bel[:8]
ekle('tarih: ay/gün yazımı (sütunda 8/25/2026 var), listede gerçek tarih',[f'{d.month}/{d.day}/{d.year}' for d in abd],[ger(d) for d in gun+[dt.date(2026,8,25)]],[(f'{d.month}/{d.day}/{d.year}',uzun(d)) for d in abd],'Tarih farklı yazılmış',True,'tablo')
ekle('tarih: olmayan gün ve listede olmayan tarih',['31.02.2026','06.08.2031','12.13.2026'],[ger(d) for d in gun],[],'Listede yok',False,'tablo',yok=['31.02.2026','06.08.2031','12.13.2026'])
AD=[('Yıldız Tekstil San. ve Tic. A.Ş.','Yıldız Tekstil Sanayi ve Ticaret Anonim Şirketi'),('Ege Lojistik Ltd. Şti.','Ege Lojistik Limited Şirketi'),('Marmara Gıda A.S.','Marmara Gıda'),
 ('Anadolu Müh. İnş. Ltd.Şti.','Anadolu Mühendislik İnşaat Limited Şirketi'),('Kuzey Ambalaj Sanayi Anonim Şirketi','Kuzey Ambalaj San. A.Ş.'),('Doruk Mak. İml. San. Tic. Ltd. Şti.','Doruk Makine İmalat Sanayi Ticaret Limited Şirketi'),
 ('Bozkır Tarım Ürn. Paz. A.Ş.','Bozkır Tarım Ürünleri Pazarlama A.Ş.'),('Körfez Nak. ve Dış Tic. L.Ş.','Körfez Nakliyat ve Dış Ticaret Ltd. Şti.'),('ATLAS ELEKTRONİK SAN TİC LTD ŞTİ','Atlas Elektronik Sanayi Ticaret Limited Şirketi'),
 ('Toros Plas. Amb.','Toros Plastik Ambalaj A.Ş.'),('Meriç Yapı Mlz.','Meriç Yapı Malzemeleri'),('Sahil Otom. Hiz.','Sahil Otomotiv Hizmetleri Ltd. Şti.')]
dolgu_ad=[f'{a} {b} A.Ş.' for a in ('Akın','Bulut','Çınar','Deniz','Erdem') for b in ('Gıda','Metal','Kimya','Enerji')]
ekle('ad: şirket türü eki ve kısaltma',[a for a,_ in AD]+dolgu_ad,[b for _,b in AD]+dolgu_ad,AD,'Ek veya kısaltma farkı',False,'tablo',ayrinti='Şirket türü eki ya da kısaltma dışında aynı. Önerileni kontrol et.')
AD2=[('Yıldız Tekstil San. ve Tic. A.Ş.','Yıldız Tekstil'),('Altria','Altria Group, Inc.'),('Bulut Holding A.Ş.','Bulut'),('Ege Lojistik','Ege Lojistik Sanayi ve Ticaret Ltd. Şti.'),('Vadi Mobilya İth. İhr. Paz. A.Ş.','Vadi Mobilya A.Ş.')]
ekle('ad: Sanayi, Ticaret gibi genel sözcükler',[a for a,_ in AD2]+dolgu_ad,[b for _,b in AD2]+dolgu_ad,AD2,'Ek veya kısaltma farkı',False,'tablo',ayrinti='Sanayi, Ticaret gibi genel sözcükler dışında aynı. Önerileni kontrol et.')
EN=[('Acme Intl Corp','Acme International Corporation'),('3M','3M Co'),('Northwind Mfg. Co.','Northwind Manufacturing Company'),('Globex GmbH','Globex'),('Initech Tech. Svc. LLC','Initech Technology Service'),('Umbra Natl Bank','Umbra National Bank PLC'),('Soylent Bros. Ltd','Soylent Brothers Limited'),('Vandelay S.A.R.L.','Vandelay'),('Hooli Mgmt Grp','Hooli Management Group Inc.')]
ekle('ad: İngilizce ek ve kısaltma',[a for a,_ in EN],[b for _,b in EN]+['Acme Industrial Corporation','Northwind Marketing Company'],EN,'Ek veya kısaltma farkı',False,'tablo')
ekle('ad: iki aday (A.Ş. ve Ltd. Şti. ikisi de listede)',['Demir Çelik'],['Demir Çelik A.Ş.','Demir Çelik Ltd. Şti.','Demir Döküm A.Ş.'],[('Demir Çelik','Demir Çelik A.Ş.')],'Ek veya kısaltma farkı',False,'tablo',ayrinti='Birden fazla benzer değer var. Önerileni kontrol et.')
# Tuzaklar: benzer görünen ama başka firma; öneri çıkmamalı
ekle('ad tuzağı: başka sektör, başka sözcük',['Yıldız Gıda A.Ş.','Ege Tel Ltd.','Ana Depo','Kuzey Yapı Denetim','Marmara 2 Lojistik A.Ş.','Mert Ticaret'],['Yıldız Tekstil A.Ş.','Ege Tekstil Ltd.','Anadolu Depo','Kuzey Yapı Market','Marmara 3 Lojistik A.Ş.','Mehmet Ticaret'],[],'Listede yok',False,'tablo',yok=['Yıldız Gıda A.Ş.','Ege Tel Ltd.','Ana Depo','Kuzey Yapı Denetim','Marmara 2 Lojistik A.Ş.','Mert Ticaret'])
# Kod, telefon, sözcük sırası (26 Aralık 2026). Önce tuzak: işaretler atılınca aynı kalan ama başka olan kodlar kendiliğinden düzeltilmemeli
KES='Rakamlar aynı ama ayrıldıkları yer farklı; başka bir kod olabilir. Önerileni kontrol et.'
ekle('kod tuzağı: A-1-23 ile A-12-3, TS12-345 ile TS123-45',['A-1-23','B-2-11','TS12-345'],['A-12-3','B-21-1','TS123-45','C-01-01'],[('A-1-23','A-12-3'),('B-2-11','B-21-1'),('TS12-345','TS123-45')],'Noktalama farkı',False,'tablo',ayrinti=KES)
ekle('sayı tuzağı: metin 12.505 ile sayı 125,05',['12.505','7.255'],[125.05,72.55,9.75],[('12.505','125.05'),('7.255','72.55')],'Noktalama farkı',False,'tablo',ayrinti=KES)
ekle('sayı: metin 1.250,37 ile sayı 1250,37 kendiliğinden düzeltilmez',['1.250,37','48.912,05'],[1250.37,48912.05,3.5],[('1.250,37','1250.37'),('48.912,05','48912.05')],'Noktalama farkı',False,'tablo',ayrinti='Sayının yazımı farklı; ondalık yerini kontrol et.')
ekle('kod: listede aynı harf ve rakamla iki aday',['AB12'],['AB-12','A-B12','CD-34'],[('AB12','AB-12')],'Noktalama farkı',False,'tablo',ayrinti='Birden fazla benzer değer var. Önerileni kontrol et.')
lok=sorted({f"{rnd.choice('ABCDEFGH')}-{rnd.randrange(1,40):02d}-{rnd.randrange(1,9):02d}" for _ in range(40)})[:25]
ekle('lokasyon: A0103 ile A-01-03',[x.replace('-','') for x in lok],lok,[(x.replace('-',''),x) for x in lok],'Noktalama farkı',True,'tablo')
siz=lambda x:'-'.join(str(int(p)) if p.isdigit() else p for p in x.split('-'))
ekle('lokasyon: A-1-3 ile A-01-03 (parçada baştaki sıfır)',[siz(x) for x in lok],lok,[(siz(x),x) for x in lok if siz(x)!=x],'Baştaki sıfır eksik',True,'tablo',ayrinti='Kodun parçalarında baştaki sıfır farklı.')
ekle('lokasyon: listede sıfırsız, tabloda sıfırlı',lok,[siz(x) for x in lok],[(x,siz(x)) for x in lok if siz(x)!=x],'Baştaki sıfır eksik',True,'liste')
ters=[x[:-2]+x[-1]+x[-2] for x in lok if x[-1]!=x[-2] and x[:-2]+x[-1]+x[-2] not in lok][:10]+['A-03-01']
ekle('lokasyon tuzağı: yakın adres ve yer değiştirmiş parça',ters,lok+['A-01-03'],[],'Listede yok',False,'tablo',yok=ters)
tel=[f'5{rnd.randrange(30,60)}{rnd.randrange(10**6,10**7):07d}' for _ in range(20)]
b1=lambda x:f'0{x[:3]} {x[3:6]} {x[6:8]} {x[8:]}'; b2=lambda x:f'+90 ({x[:3]}) {x[3:6]}-{x[6:]}'
ekle('telefon: 0532 123 45 67 ile 5321234567 (sayı)',[b1(x) for x in tel],[int(x) for x in tel],[(b1(x),x) for x in tel],'Telefon farklı yazılmış',True,'tablo',ayrinti='Aynı numara, yazımı farklı.')
ekle('telefon: +90 (532) 123-4567 ile 05321234567',[b2(x) for x in tel],['0'+x for x in tel],[(b2(x),'0'+x) for x in tel],'Telefon farklı yazılmış',True,'tablo')
ekle('telefon: tabloda sayı, listede 0090 532 ...',[int(x) for x in tel[:8]],[f'0090 {x[:3]} {x[3:]}' for x in tel[:8]],[(x,f'0090 {x[:3]} {x[3:]}') for x in tel[:8]],'Telefon farklı yazılmış',True,'tablo')
ekle('telefon: sütunda iki ülke kodu varsa kendiliğinden düzeltilmez',[b2(tel[0]),f'+49 {tel[1][:3]} {tel[1][3:]}'],['0'+tel[0],'0'+tel[1]],[(b2(tel[0]),'0'+tel[0]),(f'+49 {tel[1][:3]} {tel[1][3:]}','0'+tel[1])],'Telefon farklı yazılmış',False,'tablo',ayrinti='Aynı numara, yazımı farklı. Ülke kodu farklı olabilir. Önerileni kontrol et.')
ekle('telefon tuzağı: 13 haneli barkod telefon sayılmaz',[5321234567],[8695321234567,'869 532 123 45 67'],[],'Listede yok',False,'tablo',yok=['5321234567'])
KS=['Ayşe Yılmaz','Mehmet Ali Demir','Fatma Nur Kaya','İbrahim Çelik','Şule Öztürk','Hüseyin Şahin','Zeynep Arslan','Ömer Faruk Doğan']
v1=lambda a:f"{a.split()[-1]}, {' '.join(a.split()[:-1])}"; v2=lambda a:f"{a.split()[-1]} {' '.join(a.split()[:-1])}"
ekle('kişi adı: Yılmaz, Ayşe ile Ayşe Yılmaz',[v1(a) for a in KS],KS,[(v1(a),a) for a in KS],'Sözcük sırası farklı',False,'tablo',ayrinti='Aynı sözcükler, sırası farklı. Önerileni kontrol et.')
ekle('kişi adı: Yılmaz Ayşe ile Ayşe Yılmaz',[v2(a) for a in KS],KS,[(v2(a),a) for a in KS],'Sözcük sırası farklı',False,'tablo')
# Eski kurallar yerinde mi (iki sürümde aynı sonuç)
ekle('eski kural: boşluk',['AY-101 ','  KL 20','PR\u00a07'],['AY-101','KL 20','PR 7','ZZ 9'],[('AY-101 ','AY-101'),('  KL 20','KL 20'),('PR\u00a07','PR 7')],'Boşluk veya görünmez karakter',True,'tablo')
ekle('eski kural: Türkçe harf',['Cagdas Yapi','Gunes Insaat','Ozgur Sut'],['Çağdaş Yapı','Güneş İnşaat','Özgür Süt'],[('Cagdas Yapi','Çağdaş Yapı'),('Gunes Insaat','Güneş İnşaat'),('Ozgur Sut','Özgür Süt')],'Türkçe karakter farkı',True,'tablo')
# İşaret ve parantez anlam taşır (27 Aralık 2026, zor veri turu): metin "-250", "(250)", "250-" listedeki 250 değildir; öneri çıkar ama uygulanmaz
ekle('işaret tuzağı: metin -250, (250), 250- ve −61 ile sayı 250, 61',['-250','(250)','250-','\u221261'],[250,61,999],[('-250','250'),('(250)','250'),('250-','250'),('\u221261','61')],'Noktalama farkı',False,'tablo',ayrinti='Eksi işareti ya da parantez farklı; eksi bir değer olabilir. Önerileni kontrol et.')
ekle('işaret tuzağı: metin -123 ile metin 123',['-123','(77)'],['123','77','999'],[('-123','123'),('(77)','77')],'Noktalama farkı',False,'tablo',ayrinti='Eksi işareti ya da parantez farklı; eksi bir değer olabilir. Önerileni kontrol et.')
EKSI='Eksi işareti ya da parantez farklı; eksi bir değer olabilir. Önerileni kontrol et.'
# İkinci tur: Word ve PDF'ten kopyalanan tireler, çift işaret, köşeli ayraç; 14 biçimin her biri başka bir sayıyla
tire=[lambda n:'\u2013'+n,lambda n:'\u2014'+n,lambda n:'\u2010'+n,lambda n:'\u2011'+n,lambda n:'\u2012'+n,lambda n:'\uff0d'+n,lambda n:'--'+n,lambda n:"'-"+n,lambda n:f'-({n})',lambda n:f'[-{n}]',lambda n:f'[{n}]',lambda n:n+'\u2013',lambda n:'\u2013 '+n,lambda n:f'(-{n})']
sayi=[str(301+17*i) for i in range(len(tire))]
ekle('işaret tuzağı: kısa, uzun, kesmesiz çizgi, --N, -(N), [-N] ile sayı',[f(n) for f,n in zip(tire,sayi)],[int(n) for n in sayi]+[99],[(f(n),n) for f,n in zip(tire,sayi)],'Noktalama farkı',False,'tablo',ayrinti=EKSI)
# Harf (K3): I ve İ ayrı harftir. Türkçe ya da düz küçültmede eşitse güvenli; yalnız I/İ farkı kendiliğinden düzeltilmez
NOKTA='Türkçe harfi farklı; başka değer olabilir.'
ekle('harf tuzağı: KİL ile KIL, sır ile sir',['KİL','sır','RAF-İ1'],['KIL','sir','RAF-I1','VIDA'],[('KİL','KIL'),('sır','sir'),('RAF-İ1','RAF-I1')],'Türkçe karakter farkı',False,'liste',ayrinti=NOKTA)
ekle('harf tuzağı: SINIR ile SİNİR, KIT-7 ile KİT-7',['SINIR','KIT-7'],['SİNİR','KİT-7','VIDA'],[('SINIR','SİNİR'),('KIT-7','KİT-7')],'Türkçe karakter farkı',False,'tablo',ayrinti=NOKTA)
ekle('harf tuzağı: işaret de farklıysa',['KİL20'],['KIL-20','VIDA'],[('KİL20','KIL-20')],'Noktalama farkı',False,'tablo',ayrinti=NOKTA)
ekle('harf: Türkçe harfsiz yazım güvenli kalır',['Isik Ambalaj Sti'],['Işık Ambalaj Şti','VIDA'],[('Isik Ambalaj Sti','Işık Ambalaj Şti')],'Türkçe karakter farkı',True,'tablo')
ekle('işaret: iki tarafta da eksi varsa noktalama farkı güvenli kalır',['-1 250','A-01-03'],['-1250','A0103','999'],[('-1 250','-1250'),('A-01-03','A0103')],'Noktalama farkı',True,'tablo')
ekle('eski kural: noktalama',['AY101','KL.20-B','P-R 7'],['AY-101','KL20B','PR7'],[('AY101','AY-101'),('KL.20-B','KL20B'),('P-R 7','PR7')],'Noktalama farkı',True,'tablo')
# Tur 6 denetimi (27 Aralık 2026): anlam taşıyan işaret farkı hiçbir zaman güvenli değildir; beklenenler elle, ürünler gerçekten farklı
ISR='Anlam taşıyan işaret farklı (ondalık, kesir, eksi, + gibi). Önerileni kontrol et.'
IS=[('Boru 83,5 mm','Boru 835 mm'),('Kablo 2.5 mm','Kablo 25 mm'),('Vida 6/9"','Vida 69"'),('Rakor 12"','Rakor 12'),('C++','C'),('F#','F'),('A+ sınıfı','A sınıfı'),('5%','5'),('>7','7'),('Levha 10*20','Levha 1020'),('Cam 30×40','Cam 3040'),
 ('Oran 1:10','Oran 110'),('B&K','BK'),('P/R 7','PR7'),('-26 C sensör','26 C sensör'),('Depo -15','Depo 15'),('-33225 TL','33225 TL'),('(139457','139457'),('Halı m²','Halı m'),('Conta .8','Conta 8')]
ekle('işaret tuzağı: ondalık, kesir, inç, + % # * × : & / ve eksi',[a for a,_ in IS],[b for _,b in IS],IS,'Noktalama farkı',False,'tablo',ayrinti=ISR)
AR=[('Boru 3322-33225','Boru 332233225'),('A-33225','A3322-5'),('5-10','510')]
ekle('ayırma tuzağı: aralık ile bitişik sayı, tiresi başka yerde olan kod',[a for a,_ in AR],[b for _,b in AR]+['ZZ 1'],AR,'Noktalama farkı',False,'tablo',ayrinti=KES)
ZR=[('Ayna AB-01-3','Ayna AB_01_3'),('Kutu No. 5','Kutu No 5'),('Profil 1 250 mm','Profil 1250 mm'),('Ak-Boz A.Ş.','Ak Boz AŞ'),('"RF-20"','RF-20')]
EK=[('(8547)','-8547'),('250-','(250)'),('\u2013113','-113')]
ekle('işaret: iki yanda da eksi, yazımı farklı',[a for a,_ in EK],[b for _,b in EK],EK,'Noktalama farkı',True,'tablo')
ekle('zararsız işaret farkı güvenli kalır',[a for a,_ in ZR],[b for _,b in ZR],ZR,'Noktalama farkı',True,'tablo')
ekle('baştaki sıfır tuzağı: ondalıkta sıfır (8,05 ile 8,5)',['Boru 8,05'],['Boru 8,5','VIDA'],[('Boru 8,05','Boru 8,5')],'Baştaki sıfır eksik',False,'liste')
ekle('baştaki sıfır tuzağı: parçada I/İ de farklı',['Kİ-01-A'],['KI-1-A','VIDA'],[('Kİ-01-A','KI-1-A')],'Baştaki sıfır eksik',False,'liste')
YR=[('ISTANBUL','İstanbul'),('IZMIR','İzmir'),('DIYARBAKIR','Diyarbakır'),('BALIKESIR DEPO','Balıkesir Depo'),('Kirklareli','Kırklareli'),('Aydin','Aydın')]
ekle('yer adı: ISTANBUL, IZMIR gibi yazımlar güvenli',[a for a,_ in YR],[b for _,b in YR]+['Ankara'],YR,'Türkçe karakter farkı',True,'tablo')
ekle('yer adı değilse I/İ farkı yine kontrol',['SINIR DEPO ISTANBUL'],['SİNİR DEPO İSTANBUL','Ankara'],[('SINIR DEPO ISTANBUL','SİNİR DEPO İSTANBUL')],'Türkçe karakter farkı',False,'tablo',ayrinti=NOKTA)
ekle('listede iki ayrı kayıt varsa kontrol',['ISTANBUL DEPÖ'],['İstanbul Depo','Istanbul depo'],[('ISTANBUL DEPÖ','İstanbul Depo')],'Türkçe karakter farkı',False,'tablo',ayrinti='Birden fazla benzer değer var. Önerileni kontrol et.')
# Tur 8 denetimi: kesin zararsız iki fark. Aynı gruplar başka ayırıcıyla (en az iki ayırıcı) ve yüzde işaretinin yeri
GR=[('264 06 008','264.06.008'),('770-01-015','770.01.015'),('D.13.03','D-13-03'),('1.250.000','1 250 000'),('153_02_004','153.02.004')]
ekle('grup ayırıcısı: 264 06 008 ile 264.06.008 güvenli',[a for a,_ in GR],[b for _,b in GR],GR,'Noktalama farkı',True,'tablo')
YZ=[('%70','70%'),('% 65','65%'),('Vida %12','Vida 12%'),('Kâğıt 8,5%','Kâğıt %8,5'),('-%4','-4%')]
ekle('yüzde işaretinin yeri güvenli',[a for a,_ in YZ],[b for _,b in YZ],YZ,'Noktalama farkı',True,'tablo')
GK=[('Boru 28 2 mm','Boru 28.2 mm'),('M.2.5','M-2-5'),('12.5-13.5','12-5-13-5'),('%31 40','31 %40'),('%-9','%9'),('-$6','$6'),('%77','77'),('5.3.1 mm','5 3 1 mm')]
ekle('grup ve yüzde tuzağı: tek ayırıcı, karışık ayırıcı, işaret',[a for a,_ in GK],[b for _,b in GK],GK,'Noktalama farkı',False,'tablo',ayrinti=ISR)
ekle('grup tuzağı: gruplar farklı',['264 06 009'],['26 406 009','ZZ 1'],[('264 06 009','26 406 009')],'Noktalama farkı',False,'tablo',ayrinti=KES)
ekle('grup ve yüzde: listede iki yazım da varsa onay',['264 06 008','% 70'],['264.06.008','264-06-008','70%','%70'],[('264 06 008','264.06.008'),('% 70','70%')],'Noktalama farkı',False,'tablo',ayrinti='Birden fazla benzer değer var. Önerileni kontrol et.')
# Güçlendirme turu (27 Aralık 2026): beklenenler elle
AY=[('21827227','218.27.227'),('770-01-015','77001015'),('264 06 008','26406008'),('4410533','44-10-533'),('D.13.03','D1303'),('19 05 2207','19052207')]
ekle('grup ayırıcısı: bir yanda hiç ayırıcı yok, güvenli',[a for a,_ in AY],[b for _,b in AY],AY,'Noktalama farkı',True,'tablo',ayrinti='Harfler aynı, nokta veya işaretler farklı.')
COK='Birden fazla benzer değer var. Önerileni kontrol et.'
ekle('ayırıcısız yazım tuzağı: listede başka gruplanış da var',['21827227'],['218.27.227','21.827.227'],[('21827227','218.27.227')],'Noktalama farkı',False,'tablo',ayrinti=COK)
ekle('ayırıcısız yazım tuzağı: bu tabloda iki gruplanış var',['1-2-34','12-3-4'],['1234','ZZ'],[('1-2-34','1234'),('12-3-4','1234')],'Noktalama farkı',False,'tablo',ayrinti=COK)
TK=[('282','28.2'),('10-5','105'),('475','47.5')]
ekle('ayırıcısız yazım tuzağı: tek ayırıcı güvenli değil',[a for a,_ in TK],[b for _,b in TK],TK,'Noktalama farkı',False,'tablo')
ekle('harf tuzağı: iki yazım da Türkçe harfli (Eğe ile Ege)',['Ege Yapı','Koç Kalıp','Oz Işık'],['Eğe Yapı','Köç Kalıp','Öz Işık'],[('Ege Yapı','Eğe Yapı'),('Koç Kalıp','Köç Kalıp'),('Oz Işık','Öz Işık')],'Türkçe karakter farkı',False,'tablo',ayrinti=NOKTA)
ekle('kısa kodda harf farkı yazım hatası değil',['F-11-12','KB 2040','RAF-07-3'],['E-11-12','KD 2040','RAK-07-3'],[],'',False,'tablo',yok=['F-11-12','KB 2040','RAF-07-3'])
# Üçüncü güçlendirme (27 Aralık 2026): uzun kodda yalnız ayırıcı farkı, iki tablonun bütün değerlerinde çakışan başka kayıt yoksa kesindir. Beklenenler elle
KD=[('TR31936L','TR-31936/L'),('TR 53214 M','TR-53214/M'),('2026-90161','2026/90161'),('2026 16657','2026/16657'),('C34.25.6','C34-25-6'),('120/05/7701','120.05.7701'),('IRS/2026/00417','IRS-2026-00417'),('0450607-8','0450607/8'),('34/056-7712','340567712'),('GB\\4410 22','GB-4410-22'),('SIP2466441','SIP/24/66441'),('M6-63-733','M6-63/733')]
ekle('uzun kod: yalnız ayırıcı farklı, çakışan yok, güvenli',[a for a,_ in KD],[b for _,b in KD]+['TR-31937/L','2026/90162'],KD,'Noktalama farkı',True,'tablo',ayrinti='Harfler aynı, nokta veya işaretler farklı.')
SF=[('320.6.3215','320.06.3215'),('120.7.05110','120.07.05110'),('320-3-5000','320.03.5000')]
ekle('uzun kod: noktalı kodda düşen sıfır güvenli',[a for a,_ in SF],[b for _,b in SF]+['320.60.3215'],SF,'Baştaki sıfır eksik',True,'tablo',ayrinti='Kodun parçalarında baştaki sıfır farklı.')
ekle('uzun kod çakışması: listede iki kayıt da var',['2026 90161','TR31936L'],['2026/90161','2026-90161','TR-31936/L','TR-3193/6L'],[('2026 90161','2026/90161'),('TR31936L','TR-31936/L')],'Noktalama farkı',False,'tablo',ayrinti=COK)
ekle('uzun kod çakışması: bu tabloda başka gruplanış var',['AB12-345','AB1-2345'],['AB12345','ZZ'],[('AB12-345','AB12345'),('AB1-2345','AB12345')],'Noktalama farkı',False,'tablo',ayrinti=COK)
ekle('uzun kod çakışması: başka gruplanış listede de aynen var',['TRX4410','TR-X4410','T-RX4410'],['TR-X/4410','ZZ'],[('TRX4410','TR-X/4410'),('TR-X4410','TR-X/4410'),('T-RX4410','TR-X/4410')],'Noktalama farkı',False,'tablo',ayrinti=COK)
ekle('uzun kod çakışması: bitişik yazım, bu tabloda iki gruplanış (tek ayırıcı)',['6545921','65-45921','6545-921'],['65-45921','ZZ'],[('6545921','65-45921'),('6545-921','65-45921')],'Noktalama farkı',False,'tablo',ayrinti=COK)
SB='Sıfırlı ve sıfırsız yazım bu tabloda birlikte geçiyor; iki ayrı kod olabilir. Önerileni kontrol et.'
ekle('düşen sıfır: iki yazım aynı tabloda, kontrol',['320.6.3215','320.06.3215','120-7-05110','120-07-05110','47','0047'],['320.06.3215','120-07-05110','0047','ZZ'],[('320.6.3215','320.06.3215'),('120-7-05110','120-07-05110'),('47','0047')],'Baştaki sıfır eksik',False,'tablo',ayrinti=SB)
ekle('düşen sıfır: iki yazım tabloda, ikisi de listede yok, kontrol',['320.6.3215','320.06.3215'],['320.006.3215','ZZ'],[('320.6.3215','320.006.3215'),('320.06.3215','320.006.3215')],'Baştaki sıfır eksik',False,'tablo',ayrinti=SB)
ekle('düşen sıfır: başka kodun iki yazımı ötekini etkilemez, güvenli',['320.6.3215','150.6.4410','150.06.4410'],['320.06.3215','150.06.4410','150.6.4410'],[('320.6.3215','320.06.3215')],'Baştaki sıfır eksik',True,'tablo')
# Listede parça genişliği sabitse (aynı kalıpta en az 20 kod, o parça hepsinde aynı hanede) kısa yazım başka kod olamaz: kesin
GN=[f'320.{i:02d}.{3100+i}' for i in range(1,21)]                    # ikinci parça hep iki hane
GA=['320.6.3106','320.06.3106','320.9.3109','320.09.3109','ZZ'];GC=[('320.6.3106','320.06.3106'),('320.9.3109','320.09.3109')]
SK='Kodun parçalarında baştaki sıfır farklı.'
ekle('düşen sıfır, sabit genişlik: 20 kod, kesin',GA[:4],GN,GC,'Baştaki sıfır eksik',True,'tablo',ayrinti=SK)
ekle('düşen sıfır, sabit genişlik tuzağı: 19 kod kanıt değil, kontrol',GA[:4],GN[:19],GC,'Baştaki sıfır eksik',False,'tablo',ayrinti=SB)
ekle('düşen sıfır, sabit genişlik tuzağı: listede tek kod kısa, kontrol',GA[:4],GN+['320.7.3199'],GC,'Baştaki sıfır eksik',False,'tablo',ayrinti=SB)
ekle('düşen sıfır, sabit genişlik: öteki parça değişken, kesin',GA[:4],GN+['320.44.7','320.45.81234'],GC,'Baştaki sıfır eksik',True,'tablo',ayrinti=SK)
ekle('düşen sıfır, sabit genişlik tuzağı: 20 kodun yarısı başka kalıpta, kontrol',GA[:4],GN[:10]+[f'A-{i:02d}' for i in range(10)],GC,'Baştaki sıfır eksik',False,'tablo',ayrinti=SB)
ekle('düşen sıfır, sabit genişlik: yalnız rakam, kesin',['4711','0000004711','85','0000000085'],[f'{x:010d}' for x in [4711,85]+list(range(700,718))],[('4711','0000004711'),('85','0000000085')],'Baştaki sıfır eksik',True,'tablo')
ekle('düşen sıfır, sabit genişlik tuzağı: yalnız rakam, bir kod kısa, kontrol',['4711','0000004711'],[f'{x:010d}' for x in [4711,85]+list(range(700,718))]+['123456'],[('4711','0000004711')],'Baştaki sıfır eksik',False,'tablo',ayrinti=SB)
YK='Kodun harf ve rakamları aynı, ayırıcısı farklı ya da yalnız bir yanda. Önerileni kontrol et.'
NR=[('202690161','2026/90161'),('2026.57512','2026/57512'),('8810-4471','88104471')]
ekle('uzun kod: tek ayırıcı düşmüş ya da nokta, kontrol',[a for a,_ in NR],[b for _,b in NR],NR,'Noktalama farkı',False,'tablo',ayrinti=YK)
UT=[('12.505','12505'),('M10/80','M10-80'),('10/125mm','10-125 mm'),('1250.75','1250-75'),('12.50-13.50','12-50-13-50'),('83/50 x','83-50x'),('4x250/75','4x25075')]
ekle('uzun kod tuzağı: ondalık ve ölçü girmez',[a for a,_ in UT],[b for _,b in UT],UT,'Noktalama farkı',False,'tablo',ayrinti=ISR)
ekle('kısa noktalı kodda düşen sıfır: kontrol',['N.36.7','L.6.15'],['N.36.07','L.06.15'],[('N.36.7','N.36.07'),('L.6.15','L.06.15')],'Baştaki sıfır eksik',False,'tablo',ayrinti='Kodun parçalarında baştaki sıfır farklı. Önerileni kontrol et.')
ST=[('Vadi Yapı İth. İhr. Paz. Ltd. Şti.','Vadi Yapı A.Ş.'),('Akarsu Cam A.Ş.','Akarsu Cam Ltd. Şti.'),('Beyaz Boya Limited Şirketi','Beyaz Boya Tic. AŞ'),('Nova Foods Inc.','Nova Foods GmbH')]
ekle('ad: şirket türü farklı',[a for a,_ in ST],[b for _,b in ST]+['Ova Plastik'],ST,'Ek veya kısaltma farkı',False,'tablo',ayrinti='Şirket türü farklı (A.Ş., Ltd. Şti. gibi); başka şirket olabilir. Önerileni kontrol et.')
ekle('eski kural: yazım hatası',['Kadıköy Şubesi Depo','Bornova Aktarma Merkezi'],['Kadıkyö Şubesi Depo','Bornova Aktarma Merkzi','Karşıyaka Depo'],[('Kadıköy Şubesi Depo','Kadıkyö Şubesi Depo'),('Bornova Aktarma Merkezi','Bornova Aktarma Merkzi')],'Olası yazım hatası',False,'tablo')
pathlib.Path(__file__).with_name('durumlar.json').write_text(json.dumps(D,ensure_ascii=False,indent=0)+'\n',encoding='utf-8')
print(len(D),'durum',sum(len(x['cift'])+len(x['yok']) for x in D),'anahtar')
