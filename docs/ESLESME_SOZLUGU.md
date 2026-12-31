# Eşleşme kontrolü: tarih, baştaki sıfır, ek ve kısaltma

İki liste eşleşmediğinde (DÜŞEYARA #YOK) program her farklı değer için nedeni ve öneriyi söyler. Bu belge 26 Aralık 2026'da eklenen
dört kuralı, sözlüğün nereden geldiğini ve gerçek veride ne ölçüldüğünü anlatır. Kurallar tarayıcıda `html/src/fx.js`
(`classifyExtra`, `classifyNames`), eklentide `excel/src/Otoformul.vba` (`ClassifyExtra`, `ClassifyNames`) içindedir; ikisi aynı sözlükten
(`html/src/eslesme_sozluk.json`) ve aynı sınama durumlarından (`html/test/eslesme/durumlar.json`) beslenir.

## Kurallar ve sırası

| Sıra | Neden | Ne zaman | Kendiliğinden düzeltilir mi |
|---|---|---|---|
| 1 | Sayı metin olarak kayıtlı | Biri sayı, öbürü aynı sayının metni (sonda boşluk olabilir) | Evet |
| 2 | Tarih farklı yazılmış | İki değer aynı gün: `1.1.2026`, `1.01.2026`, `01.01.2026`, `2026-01-01`, `1.1.26` ya da gerçek tarih hücresi | Evet; gün ile ay karışabiliyorsa hayır |
| 3 | Baştaki sıfır eksik | İki taraf da yalnız rakam, baştaki sıfırlar atılınca aynı | Evet; listede buna uyan iki değer varsa hayır |
| 4 | Telefon farklı yazılmış | Son 10 hane aynı; baştaki 0, ülke kodu ya da işaretler farklı (`0532 123 45 67`, `+90 (532) 123-4567`, `5321234567`) | Evet; sütunda birden fazla ülke kodu varsa hayır |
| 5 | Boşluk, Türkçe harf, büyük/küçük harf | Önceki kurallar | Evet |
| 6 | Noktalama farkı | İşaretler atılınca aynı (`A0103` ile `A-01-03`, `34ABC123` ile `34 ABC 123`) | Evet; aşağıdaki durumlarda hayır |
| 7 | Baştaki sıfır eksik (kod parçasında) | Harf ve rakam öbekleri aynı, rakam öbeklerinde yalnız baştaki sıfır farklı (`A-1-3` ile `A-01-03`) | Evet; listede iki aday varsa hayır |
| 8 | Ek veya kısaltma farkı | Şirket türü eki, kısaltma ya da genel sözcük dışında aynı ad | Hayır, öneri olarak çıkar; şirket türü farklıysa (`A.Ş.` ile `Ltd. Şti.`) ayrı açıklamayla |
| 9 | Sözcük sırası farklı | Yalnız harften oluşan aynı sözcükler başka sırada (`Yılmaz, Ayşe` ile `Ayşe Yılmaz`) | Hayır |
| 10 | Olası yazım hatası | Bir iki harf farklı | Hayır |

**Noktalama farkı ne zaman kendiliğinden düzeltilmez (26 Aralık 2026):** İşaretleri atınca aynı kalan iki kod aynı kod olmayabilir.
Eskiden `A-1-23` ile `A-12-3`, `TS12-345` ile `TS123-45`, metin `12.505` ile sayı `125,05` "kesin" sayılıp düzeltiliyordu. Artık öneri çıkar ama
uygulanmaz, eğer: (1) iki tarafta rakamların arasına işaret düşen yerler çelişiyorsa (biri öbürünün alt kümesi değilse),
(2) karşı taraf sayıysa ve metinde nokta ya da virgül varsa (ondalık yeri belirsiz), (3) listede aynı harf ve rakamla iki aday varsa.
(4) **İşaret ve parantez (27 Aralık 2026):** bir taraf eksi yazılmış sayıysa (`-250`, `−250`, `250-`, muhasebe yazımıyla `(250)`) ve öbür taraf
değilse. Eskiden metin `-250` ve `(250)` listedeki 250'ye "kesin" düzeltiliyordu; eksi işareti noktalama değildir, değerin kendisidir.
Artı işareti (`+45`) değeri değiştirmediği için bu kurala girmez.

**Uzun kodda ayırıcı farkı veriye bakılarak kesin sayılır (27 Aralık 2026):** `TR-31936/L` ile `TR31936L`, `2026/90161` ile `2026-90161`,
`320.06.3215` ile `320.6.3215`. Koşullar: (1) değer kod biçiminde: `. - / \ _` ya da boşlukla ayrılmış harf ve rakam öbekleri, en az 5 harf ve
rakam, en az 3'ü rakam, harf öbeği en çok 4 harf; (2) listede aynı harf ve rakamlarla başka kayıt yok; (3) bu tablonun bütün değerlerinde (listede
aynen bulunanlar dahil) aynı harf ve rakamlar başka yerden bölünmemiş. Çakışma varsa o değerlerin hepsi tek tek sorulur; `AB12-345` ile `AB1-2345`
tabloda birlikteyken listedeki `AB12345`e eskiden ikisi de kendiliğinden bağlanıyordu. Aynı yerden bölünmüş iki yazım (`2026/90161`, `2026-90161`)
bir tabloda birlikte geçiyorsa tek kayıt sayılır; listede ikisi de varsa sorulur.
Girmeyenler: ondalık olabilen (`12.505`, `1250.75`), ölçü (`6/9 "`, `M10-80`, `4x250/75`, birimle biten), kısa kod, yalnız rakamdan oluşup tek
ayırıcısı düşmüş yazı (`202690161` ile `2026/90161`; öneri çıkar, toplu onaylanabilir), harf ve eksi farkı.

**Telefonda ülke kodu:** yalnız `+` ya da `00` ile yazılmışsa tanınır; `869 532 123 45 67` gibi 13 haneli bir kod telefon sayılmaz.

## Değişenler listesi ve geri alma

Her düzeltme, eski ve yeni değeriyle bir listeye yazılır; yanlış düzeltilen tek satır geri alınabilir.

- **Eklenti:** düzeltmeden sonra dosyada `Eslesme_Degisenler` sayfası açılır (zaman, sayfa, hücre, eski değer, yeni değer, neden). `Geri al`
  sütununu Evet (İngilizce arayüzde Yes) yapıp **Eşleşme düzeltmelerini geri al** komutu çalıştırılır. Hiçbir satır işaretli değilse komut
  son düzeltmenin tamamını geri almayı sorar. Ctrl+Z yine çalışır ama başka bir işlemden sonra kaybolur; sayfa kalıcıdır.
- **Tarayıcı:** eşleşme ekranında "Değişenler" tablosu çıkar; her satırın **Geri al** düğmesi ve **Tümünü geri al** vardır.
- İki sürümde de düzeltmeden sonra elle değiştirilmiş hücreye dokunulmaz ve kaç hücrenin atlandığı söylenir.
- Geri alma hücrenin türünü (metin, sayı, tarih, formül) ve biçimini de döndürür; eklentide Ctrl+Z'den sonra sayfadaki satırların Durum'u
  "Geri alındı" olur.

## Hangi taraf değişir (28 Aralık 2026)

Bu tablodaki eşleşmeyen değeri listedeki gibi yazmak hiçbir satırı bozmaz; listeyi değiştirmek, o liste değerini kullanan öteki satırları bozar.

- Liste değeri şu an bir satırla eşleşiyorsa ya da iki ayrı değer aynı liste değerine bakıyorsa **bu tablo** değişir.
- Sayı, metin ve tarih farkında karışık türlü olan taraf düzelir: bu tablo karışıksa bu tablo; yalnız liste karışıksa ve aykırı tür azınlıktaysa liste.

Neden: 100.000 satırlık kitapta barkodun yarısı sayı, yarısı metindi; liste sayıya çevrilince metin olan 50.141 satır eşleşmez oldu. Web'de `sideFix`,
eklentide `SideFix`; ortak durumlar `html/test/eslesme/karisik.json`. Gerçek Excel'de yeniden denenmedi.

**Tarihte gün mü ay mı:** Noktalı yazım (`1.2.2026`) gün-ay okunur. Eğik çizgi ve tirede (`1/2/2026`) sıra sütunun bütününden anlaşılır:
sütunda ilk parçası 12'den büyük bir değer varsa gün-ay, ikinci parçası 12'den büyük bir değer varsa ay-gün. Hiçbiri yoksa gün-ay denenir,
öneri "kontrol et" olarak çıkar ve kendiliğinden uygulanmaz. İki haneli yıl Excel gibi okunur (00-29: 2000'ler, 30-99: 1900'ler).

**Düzeltme hangi tarafa yazılır:** Tarihte metin olan taraf gerçek tarihe döner ve karşı taraftaki tarihlerin biçimini alır. Baştaki sıfırda
sıfırı eksik olan taraf, öbür taraftaki gibi metin olarak yazılır.

**Ek ve kısaltma nasıl karşılaştırılır:** Ad, harf ve rakam öbeklerine ayrılır; tek harfler birleşir (`A.Ş.` → `as`). Bağlaçlar atılır,
adın sonundaki şirket türü ekleri atılır. Kalan öbekler sırayla karşılaştırılır: ilk öbek aynı olmalı; sonrakiler ya aynı ya da biri
öbürünün kısaltması olmalı. Kısaltma iki yoldan tanınır:

- **Noktayla bitiyorsa** harfleri sırayla karşı sözcükte geçmeli: `Müh.` → Mühendislik, `Ürn.` → Ürünleri, `Elkt.` → Elektronik. Sözlük gerekmez.
- **Noktasızsa** sözlükte olmalı ve karşı sözcük sözlükteki karşılığıyla başlamalı: `TIC` → Ticaret, `INTL` → International.
  Bu yüzden `Ege Tel Ltd.` ile `Ege Tekstil Ltd.` eşleşmez (`tel` yalnız telephone ile başlayan sözcüğün kısaltmasıdır).

Bu tutmazsa ikinci deneme yapılır: Sanayi, Ticaret, İthalat, İhracat, Pazarlama, Grup, Holding gibi genel sözcükler de atılır
(`Yıldız Tekstil San. ve Tic. A.Ş.` ile `Yıldız Tekstil`). Listede buna uyan birden fazla ad varsa ilki önerilir ve "birden fazla benzer değer var" denir.

## Sözlük (`html/src/eslesme_sozluk.json`)

| Alan | İçerik | Kaynak |
|---|---|---|
| `son` (76) | Adın sonundan atılan şirket türü ekleri: A.Ş., Ltd. Şti., Inc, Corp, LLC, GmbH, S.A., B.V., S.p.A. ... | Türkçe ekler elle; dünya ekleri [cleanco](https://github.com/psolin/cleanco) paketinin 60'tan fazla ülkeyi kapsayan listesiyle karşılaştırıldı (mbh, pao, sdn, pty, pvt o listede yok, elle eklendi) |
| `bag` (3) | ve, and, und | Elle |
| `genel` (20) | İkinci denemede atılan genel sözcükler | Elle |
| `kisaltma` (185 kısaltma, 298 karşılık) | Noktasız da tanınan kısaltma ve karşılığının başlangıcı | Türkçe 99 kısaltma elle, gerçek unvanlarda görülenlerle karşılaştırıldı (Haziran 2019 yabancı sermayeli firmalar listesinden 96 unvan: `ŞTİ` 45, `LTD` 44, `TİC` 37, `SAN` 22 kez). İngilizce 86 kısaltma [USPS Publication 28, Appendix G](https://pe.usps.com/text/pub28/28apg.htm) iş sözcükleri listesinden (2.327 sözcük) alındı; aday 108 kısaltmanın o listede bulunmayan 18'i eklenmedi (bros ayrıca eklendi) |

Sözlüğe sözcük eklemek: JSON'a küçük harf ve Türkçe harfsiz yaz (`müh` değil `muh`), sonra `python3 html/build.py` ve
`cd excel && python3 build_vba.py`. Eklentideki kopyayı `excel/gen_es.py` üretir (`excel/src/Otoes_gen.vba`, elle değiştirilmez).

## Gerçek veride ölçüm (26 Aralık 2026)

Tarayıcı işlev düzeyinde (eklentinin hücrede gördüğü ham değerlerle), eklenti LibreOffice'te çalıştırıldı.

| Küme | Önce | Sonra | Yanlış öneri |
|---|---|---|---|
| S&P 500 şirketleri: Wikipedia adı ↔ SEC'deki adı (iki bağımsız kaynak, 484 farklı yazım) | 39 | 376 | 0 |
| Gerçek Türk unvanı: kısaltmalı yazım → açık yazım (55) | 0 | 55 | 0 |
| Gerçek Türk unvanı: açık yazım → kısaltmalı yazım (39) | 0 | 39 | 0 |
| Gerçek Türk unvanı: kısa ad → tam unvan (95) | 3 | 93 | 0 |
| Listede olmayan 48 Türk firması (tuzak) | | | 0 |
| Listede olmayan 250 S&P şirketi (tuzak) | | | 4, hepsi eski yazım hatası kuralından (`HP Inc.` → `XP Inc.`), hiçbiri kendiliğinden uygulanmıyor |
| 13 haneli barkod: metin ve sonda boşluk ↔ sayı (120) | tarayıcı 111, eklenti 120 | 120 | 0 |
| Baştaki sıfır kaybolmuş (40) | 0 | 40 | 0 |
| Tarih, beş yazım birleşimi (150) | 0 | 150 | 0 |

Farklı sektörlerin alanları (24 durum, 550 anahtar; lokasyon, telefon, IBAN, plaka, vergi no, posta kodu, kişi adı, e-posta, stok kodu):

| Alan | Önce | Sonra |
|---|---|---|
| Lokasyon `A-1-3` ile `A-01-03` | 0 / 29 | 29 / 29 |
| Telefon: `0532 123 45 67` ya da `+90 (532)…` ile `5321234567` | 0 / 60 | 60 / 60 |
| Kişi adı: `YILMAZ, Ayşe`, `Yılmaz Ayşe` ile `Ayşe Yılmaz` | 0 / 24 | 24 / 24 (öneri) |
| Lokasyon bitişik, plaka, IBAN, vergi no, posta kodu, e-posta, stok kodu | 273 / 275 | 275 / 275 |
| Metin `1.250,50` ile sayı `1250,5` | 24 / 25, kendiliğinden düzeltiliyordu | 24 / 25, yalnız öneri |
| `A. Yılmaz` ile `Ayşe Yılmaz`, `SIP-000123` ile `123`, beden (`S` ile `Small`), renk (`K.Mavi` ile `Koyu Mavi`) | bulunmuyor | bulunmuyor (bilerek) |

S&P kümesinde bulunamayan 108 ad gerçekten başka yazılmış: `Amazon` ile `AMAZON COM INC`, `A. O. Smith` ile `SMITH A O CORP`,
`Bank of America` ile `BANK OF AMERICA CORP /DE/`. Bunları kural bulamaz; eş adlar listesi gerekir.

## Gerçek Excel denemesi (26 Aralık 2026, Microsoft 365, Windows 11)

İki sayfalı, 40 satırlık dosya (`Siparis` ve `Liste`), dört sütun sırayla denendi:

| Sütun | Sonuç |
|---|---|
| Barkod (metin ve sonda boşluk ↔ sayı) | 40 satır bulundu, "Metin olarak kayıtlı sayı: 40"; düzeltince "40 hücre düzeltildi. Tüm satırlar eşleşti." |
| Kod (sayı ↔ sıfırla başlayan metin) | 40 satır, "Baştaki sıfır eksik: 40"; hücreler `0099499140` gibi metne döndü |
| Tarih (`4.10.2026` metin ↔ gerçek tarih) | 40 satır, "Tarih farklı yazılmış: 40"; hücreler gerçek tarihe döndü (`04.10.2026`) |
| Firma (kısaltmalı ↔ açık unvan) | 10 farklı ad, 40 satır, "Ek veya kısaltma farkı (kontrol et)"; rapor sayfasında 10 öneri doğru hedefte, Düzelt sütunu Hayır |

Bulunan hata: sayıya dönen 13 haneli barkod `8,6907E+12` görünüyordu (Genel biçim). Düzeltildi: 11 haneden uzun tam sayı `0` biçimiyle yazılıyor;
`excel/test/ar/eslesme.py` U5 durumu. Düzeltme gerçek Excel'de yeniden denenmedi.

## Bilinen sınır

- Tarayıcı dosyayı okurken metin yazılmış tarihi tarihe, metin yazılmış sayıyı sayıya çevirir. Bu yüzden tarayıcıda tarih ve barkod farkı
  eşleşme ekranına hiç gelmez, okurken eşleşir; eklenti hücreye dokunmadığı için aynı farkı bulur ve düzeltmeyi önerir. Sonuç aynıdır
  (satırlar eşleşir), yol farklıdır. Tarayıcı bu durumda "Excel'deki dosyada DÜŞEYARA #YOK verir" demiyor; boşluk farkında diyor.
- `VISA INC.` ile `Visa Inc.`: tarayıcı "Türkçe karakter farkı" der (I ve İ ayrımı yüzünden), eklenti Excel'in bunları zaten eşleştirdiğini
  söyler. S&P kümesinde 484 adın 10'u. Bu durum gerçek Excel'de denenmedi.
- Ay adıyla yazılmış tarih (`1 Ocak 2026`) tanınmaz.
- Baş harflerden oluşan kısaltma (`OSB` ile Organize Sanayi Bölgesi) tanınmaz.
- Eklentide 500 anahtar, 2.000 satırlık listede yazım hatası araması LibreOffice'te iki dakika sürdü; gerçek Excel'de süre ölçülmedi.
- **I ve İ (27 Aralık 2026):** iki yazım Türkçe küçültmede (`ISI`, `ısı`) ya da düz küçültmede (`IST-01`, `ist-01`) eşitse fark güvenlidir.
  Yalnız I/İ/ı/i ile ayrılan öteki çiftler (`KIL` ile `KİL`, `sır` ile `sir`) başka bir değer olabilir: öneri çıkar,
  kendiliğinden uygulanmaz. Bir taraf bütünüyle Türkçe harfsizse ve öbüründe ç, ğ, ö, ş, ü varsa (`Cagdas Yapi`) fark yine güvenlidir. İki taraf da Türkçe harfliyse (`Ege Yapı` ile `Eğe Yapı`) sorulur.
- **Eksi işareti:** tire biçimlerinin hepsi (`-`, `–`, `—`, `‑`, `−`), `--N`, `-(N)`, `[-N]`, `'-N` ve sondaki tire eksidir; işaretsiz sayıyla güvenli sayılmaz.
- **Yer adları:** `ISTANBUL`, `IZMIR`, `DIYARBAKIR`, `Aydin` gibi 13 yer adında I/İ farkı güvenlidir (sözlükte `il`): bu yazım başka bir sözcük olamaz.
  Genel kural yapılamaz, çünkü `KIL` ile `KİL` da aynı görünür. Listede aynı adın iki ayrı kaydı varsa öneri yine onay ister.
- **Anlam taşıyan işaretler:** ondalık nokta ve virgül, `/`, `:`, inç, `+`, `%`, `*`, `×`, `#`, `&`, `°`, eksi ve tanınmayan her işaret iki yanda aynı yerde
  değilse fark güvenli değildir (`83,5 mm` ile `835 mm`, `C++` ile `C`). Zararsız sayılanlar: boşluk, tire, sözcük noktası, tırnak, ayraç, alt çizgi.
  Rakamların arasındaki tire yalnız öbür yazım hiç ayraçsızsa (`A0103` ile `A-01-03`) zararsızdır; aralıkta (`3322-33225`) değildir.
- **Kesin zararsız iki fark:** grupları aynı olup en az iki yerde aynı ayırıcıyla bölünen kod (`264 06 008`, `264.06.008`, `264-06-008`; `D.13.03`, `D-13-03`)
  ve yüzde işaretinin yeri (`%70`, `70%`, `% 70`) güvenlidir. Tek ayırıcıda (`28.2` ile `28 2`), karışık ayırıcıda (`12.5-13.5`) ve listede iki yazım da
  ayrı kayıtsa onay istenir. `28.2` ile `28,2` de onay ister.
- **Okurken birleştirme (27 Aralık 2026):** bir sütunda `250` ile `-250`, `C` ile `C++`, `KIL` ile `KİL`, `Ege` ile `Eğe` artık tek yazıma inmez; ayrı sayılır
  ve notta yazılır. Eksinin yazımları (`-250`, `(250)`, `250-`, U+2212) aynı değerdir. Yazım kümeye ancak oradaki her yazımla uyuşuyorsa girer.
- **Ayırıcısız yazım:** `21827227` ile `218.27.227` güvenlidir (öteki yanda en az iki ayırıcı). Aynı rakamların başka gruplanışı listede ya da
  tabloda varsa sorulur. Tek ayırıcıda (`28.2` ile `282`) her zaman sorulur.
- **Kısa kodda harf farkı:** rakamlı ve yan yana dört harfi olmayan kodda (`F-11-12` ile `E-11-12`) yazım hatası önerilmez. Bedeli: `KLR-20` yerine
  `KRL-20` yazılmışsa da öneri çıkmaz, "Listede yok" görünür.
- **Toplu onay:** aynı türden onaylar tek satırdadır. Birden fazla adayı olan ya da harf (`KIL`, `KİL`), şapka (`Kar`, `Kâr`), eksi, ondalık, ayrılma yeri (`10-20`, `1020`) ya da şirket türü (`A.Ş.`, `Ltd. Şti.`) farkı olan değerlerde toplu onay verilmez, tek tek bakılır.
- **Düşen sıfır, iki yazım birlikte (27 Aralık 2026):** `320.6.3215` ile `320.06.3215` kontrol edilen tabloda birlikte geçiyorsa iki ayrı kod olabilir;
  kesin sayılmaz, tek toplu onayla sorulur. Yalnız biri varsa ve listede tek adayı varsa kesindir.
  Listedeki aynı kalıpta (harf ve rakam öbeklerinin sırası aynı) en az 20 kod varsa ve farklı olan öbek hepsinde aynı uzunluktaysa kısa yazım başka kod
  sayılmaz, kesin kalır. Sınırı: listede hiç bulunmayan gerçek bir kısa kod bu durumda uzun koda bağlanır.
- **Noktalı kod sütunu (27 Aralık 2026):** birden çok ayraçlı yazı yalnız geçerli binlikse sayıdır: ilk öbek 1-3 hane ve sıfırla başlamaz, sonrakiler üç hane,
  en çok bir ondalık kısım (`1.250.000`, `1.250,50`; virgülle Hint yazımı `12,34,567` de). Sütun noktalı yazılardan oluşuyor ve biri buna uymuyorsa
  (`150.6.19.177`) sütun koddur, yazıldığı gibi kalır. Sayı sütunundaki tek tük bozuk yazım (`14..75`, `4.5.6,7`, `1.250.00`) boş sayılır, satır
  numarasıyla yazılır. Hepsi üçlü öbekli sütun (`150.100.200`) belirsizdir: tür seçiminin yanında nasıl okunduğu yazar.
  Başlık kod demiyorsa (Hesap, Material, Ürün, Kodu gibi değilse) ve en az 20 noktalı değerin %95'i geçerli binlikse sütun sayı kalır: `Net` sütununda tek
  `1.250.00` bütün sütunu kod yapmaz. Değer azsa ya da oran arada kalıyorsa sütun kod okunur ve ilk ekranda "Sayı yap" / "Kod kalsın" diye sorulur;
  eklentide aynı not özet sayfasının başında ve pano kurulunca çıkan iletide yazar.
- **`1.234` binlik mi ondalık mı (1 Ocak 2027):** önce sütundaki kesin yazımlar oylanır. İki anlamlı değer oylamaya rağmen binliğe ancak kesin kanıtla döner: aynı ayracı binlik kullanan
  hücre (`1.234,50`). Yalnız Türkçe arayüzde noktalı yazımda bütün ondalıklar binliksiz ve iki kuruşluysa (`4321.50`; en az iki tane ve iki anlamlıların dörtte biri kadar) bu da yeter; aralarında `12.75` gibi küçükler varsa yetmez.
  `0,750` ya da `1250,375` gibi üç haneli kesin ondalık bunu engeller; tek bir `1250,50` kanıt değildir. Kesin olmayan okuma ilk ekranda (Özet, Pano), tür seçiminin yanında ve notlarda yazar;
  eklentide birleştirme bitince ileti çıkar. Web: `sepTally`, `sepRule`; eklenti: `SepTally`, `SepRule`.
- **Sayı karşılaştırması (1 Ocak 2027):** formül ekranı ve eklentinin süzgeci sayıları Excel gibi 15 anlamlı haneyle karşılaştırır (4116,48 + 270,54 = 4387,02). İki yanı tam sayı olan çift
  ham karşılaştırılır; 16 haneli iki kod eşit sayılmaz. Web: `same15`, `add15`; eklenti: `Same15`.
- Tarayıcıda türü elle Kimlik yapınca eşleşme ve formül ekranı da sütunu yazıldığı gibi okur; tablodaki öteki düzeltmeler durur. Dört haneli ilk
  öbeği yıl gibi okunabilen kodun (`3764.2.9`) hepsi geçerli tarihse sütun tarih sanılır (önceden de böyleydi); tür elle seçilir.
