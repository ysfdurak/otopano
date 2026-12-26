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
AD2=[('Yıldız Tekstil San. ve Tic. A.Ş.','Yıldız Tekstil'),('Altria','Altria Group, Inc.'),('Bulut Holding A.Ş.','Bulut'),('Ege Lojistik','Ege Lojistik Sanayi ve Ticaret Ltd. Şti.'),('Vadi Mobilya İth. İhr. Paz. Ltd. Şti.','Vadi Mobilya A.Ş.')]
ekle('ad: Sanayi, Ticaret gibi genel sözcükler',[a for a,_ in AD2]+dolgu_ad,[b for _,b in AD2]+dolgu_ad,AD2,'Ek veya kısaltma farkı',False,'tablo',ayrinti='Sanayi, Ticaret gibi genel sözcükler dışında aynı. Önerileni kontrol et.')
EN=[('Acme Intl Corp','Acme International Corporation'),('3M','3M Co'),('Northwind Mfg. Co.','Northwind Manufacturing Company'),('Globex GmbH','Globex'),('Initech Tech. Svc. LLC','Initech Technology Service'),('Umbra Natl Bank','Umbra National Bank PLC'),('Soylent Bros. Ltd','Soylent Brothers Limited'),('Vandelay S.A.R.L.','Vandelay'),('Hooli Mgmt Grp','Hooli Management Group Inc.')]
ekle('ad: İngilizce ek ve kısaltma',[a for a,_ in EN],[b for _,b in EN]+['Acme Industrial Corporation','Northwind Marketing Company'],EN,'Ek veya kısaltma farkı',False,'tablo')
ekle('ad: iki aday (A.Ş. ve Ltd. Şti. ikisi de listede)',['Demir Çelik'],['Demir Çelik A.Ş.','Demir Çelik Ltd. Şti.','Demir Döküm A.Ş.'],[('Demir Çelik','Demir Çelik A.Ş.')],'Ek veya kısaltma farkı',False,'tablo',ayrinti='Birden fazla benzer değer var. Önerileni kontrol et.')
# Tuzaklar: benzer görünen ama başka firma; öneri çıkmamalı
ekle('ad tuzağı: başka sektör, başka sözcük',['Yıldız Gıda A.Ş.','Ege Tel Ltd.','Ana Depo','Kuzey Yapı Denetim','Marmara 2 Lojistik A.Ş.','Mert Ticaret'],['Yıldız Tekstil A.Ş.','Ege Tekstil Ltd.','Anadolu Depo','Kuzey Yapı Market','Marmara 3 Lojistik A.Ş.','Mehmet Ticaret'],[],'Listede yok',False,'tablo',yok=['Yıldız Gıda A.Ş.','Ege Tel Ltd.','Ana Depo','Kuzey Yapı Denetim','Marmara 2 Lojistik A.Ş.','Mert Ticaret'])
# Eski kurallar yerinde mi (iki sürümde aynı sonuç)
ekle('eski kural: boşluk',['AY-101 ','  KL 20','PR\u00a07'],['AY-101','KL 20','PR 7','ZZ 9'],[('AY-101 ','AY-101'),('  KL 20','KL 20'),('PR\u00a07','PR 7')],'Boşluk veya görünmez karakter',True,'tablo')
ekle('eski kural: Türkçe harf',['Cagdas Yapi','Gunes Insaat','Ozgur Sut'],['Çağdaş Yapı','Güneş İnşaat','Özgür Süt'],[('Cagdas Yapi','Çağdaş Yapı'),('Gunes Insaat','Güneş İnşaat'),('Ozgur Sut','Özgür Süt')],'Türkçe karakter farkı',True,'tablo')
ekle('eski kural: noktalama',['AY101','KL.20-B','P/R 7'],['AY-101','KL20B','PR7'],[('AY101','AY-101'),('KL.20-B','KL20B'),('P/R 7','PR7')],'Noktalama farkı',True,'tablo')
ekle('eski kural: yazım hatası',['Kadıköy Şubesi Depo','Bornova Aktarma Merkezi'],['Kadıkyö Şubesi Depo','Bornova Aktarma Merkzi','Karşıyaka Depo'],[('Kadıköy Şubesi Depo','Kadıkyö Şubesi Depo'),('Bornova Aktarma Merkezi','Bornova Aktarma Merkzi')],'Olası yazım hatası',False,'tablo')
pathlib.Path(__file__).with_name('durumlar.json').write_text(json.dumps(D,ensure_ascii=False,indent=0)+'\n',encoding='utf-8')
print(len(D),'durum',sum(len(x['cift'])+len(x['yok']) for x in D),'anahtar')
