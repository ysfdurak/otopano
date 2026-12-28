# Otopano: proje dokümanı

Sürüm 1.1.3. Yaşayan belge: kod değişince aynı commit'te güncellenir. Son güncelleme: 24 Aralık 2026. Önceki kararlar: [KULLANICI_GOZUYLE.md](KULLANICI_GOZUYLE.md), küp arşivi: [ARSIV.md](ARSIV.md), Copilot karşılaştırması: [karsilastirma/KARSILASTIRMA.md](karsilastirma/KARSILASTIRMA.md).

**Nasıl okunur.** 15 dakika: ilk üç bölüm. Bir saat: "İçeride ne oluyor", "Kararlar" ve bulgu tabloları. Mülakattan önce sondaki sorular.

## Bir bakışta

| | |
| --- | --- |
| **Ne** | Excel raporunu olduğu gibi okur, tek sayfalık yönetici özetine çevirir, raporda yazan toplamların tutup tutmadığını denetler |
| **Kimin için** | Her ay rapor hazırlayan ve raporun doğruluğundan sorumlu olan kişi |
| **İki biçim** | Tarayıcıda tek dosya (`dist/Otopano.html`), Excel'de eklenti (`dist/Otopano.bas`); kurallar iki dilde, sonuç aynı |
| **Gizlilik** | Dosya bilgisayardan çıkmaz; sayfa dışarıya bağlanamaz (`connect-src 'none'`) |
| **Yapay zekâ** | Yok. Aynı dosya her zaman aynı sonucu verir, her sayının satırları açılır |

## Sorun ve kararlar

**Sorun.** İnsanların elindeki Excel veri listesi değil rapordur: aylar yan yana, hücreler birleşik, arada toplam satırları var. Hazır araçlar düzgün tablo ister. Raporu elle düzeltmek saat alır, üstelik raporun kendi toplamı yanlışsa kimse fark etmez.

| Karar | Neden | Bedeli |
| --- | --- | --- |
| Raporu **olduğu gibi oku** | Düzeltme işi kullanıcıdan alınsın | Her rapor biçimi için ayrı kural ve deneme |
| Toplamları **satırlardan yeniden hesapla** | Yanlış toplam üst yönetime gitmesin | Emin olunmayan yerde susmak gerekir; yoksa yanlış alarm güveni bitirir |
| Değişimi **tutara göre** sırala | Yüzde küçük tabanda büyür | Küçük ama hızlı artan grup altta kalır |
| Kullanıcının sayfasına **yazma** | Rapor bozulmasın | Eklentide ek sayfa açılır |
| Yakın milyonlar **iki ondalık** (24 Aralık 2026) | 1.028.137 ile 1.147.155 "1 Mn" ve "1,1 Mn" yazıyordu | Yalnız aynı grafikte farklı değer aynı yazıya düşerse; yoksa tek ondalık kalır |

## Teknoloji seçimleri

| Seçim | Neden | Elenen |
| --- | --- | --- |
| Tek HTML dosyası | E-postayla gider, çift tıkla açılır | Sunuculu uygulama (dosya dışarı çıkar), masaüstü program (kurulum izni) |
| Excel eklentisi VBA | Kurum bilgisayarında ek izin istemez, internetsiz | Office eklenti mağazası (yönetici onayı, internet) |
| Kural tabanlı okuma | Nedeni açıklanır, tekrar edilebilir | Dil modeli: veri dışarı çıkar, aynı dosya iki kez farklı okunabilir |
| SQLite arşivi (küp arşivi) | Yıllar sonra da açılan tek dosya | Tarayıcı deposu tek başına (silinince gider) |

## Ne işe yarar
Excel raporunu, sayılarının nereden geldiği belli olan tek sayfalık yönetici özetine çevirir. Tarayıcıda tek dosya (`dist/Otopano.html`), Excel'de eklenti (`dist/Otopano.bas`). İkisi aynı sonucu verir.

## İçeride ne oluyor
```
dosya / yapıştırma
  → okuma (data.js sheetRows)        saat, tarih, birleşik hücre
  → tablolara ayırma (denetim.js splitTables ↔ DnSplit) bir sayfada birden çok tablo, tekrar eden başlık
  → rapor biçimini düzeltme (tidy.js ↔ Otoduz.vba)
        iki satır başlık → boş tekrarlar → süreler → yan yana dönemler
  → temizleme (buildDataset)         toplam satırı, yazım farkı, aykırı satır
  → denetim (denetim.js ↔ Otodenet.vba) raporda yazan toplamlar satırlardan yeniden hesaplanır
  → roller (ozRoles ↔ OzRoles)       tarih, ölçü, plan, kırılım: önce değere, sonra ada bakar
  → özet (ozModelZaman/Stok/Liste)   kartlar, ne değişti, dikkat edilecekler
  → çıktı                            ekran, PDF, görsel, metin, formüllü Excel
```

## 22 Aralık 2026 değerlendirmesi: ne bulundu, ne değişti
Yöntem: programı bilmeyen biri gibi, insanların elindeki türden altı dosyayla denendi. Eski testlerin hepsi yeşildi; bulguların hiçbirini yakalamıyordu, çünkü örnek dosyaların hepsi düzgün listeydi.

| Bulgu | Önce | Sonra |
| --- | --- | --- |
| Birleştirilmiş hücre | İzmir'in üç vardiyasından yalnız biri sayılıyordu (7.210); uyarı yoktu | Metin alttaki satırlara da sayılır, bildirilir |
| Ayları yan yana rapor | "Nisan toplamı", "Mart / Toplam oranı" gibi anlamsız kartlar | "Eki 2026 için Satış 1,8 Mn, önceki aya göre −%8,7" |
| Yaş, puan, yüzde | Toplanıyordu ("Oran %1.182") | Ortalaması alınır |
| Metin sayılar (eklenti) | Özet sessizce 0 yazıyordu | Kopyada sayıya çevrilir |
| Eklentinin düzeltmeleri | Kullanıcının hücrelerine yazılıyordu | "(temiz)" adlı kopyaya yazılır |
| Dikkat listesi | Küçük tabanlı yüzdeler üstteydi (+%1.046) | Kendi geçmişiyle kıyas ve tutara göre sıra; asıl kaynak (MB-105, +97,4 bin) üstte |
| Biten projeler | "Bitiş geçti" diye listeleniyordu | Bitti / İptal sayılmaz |
| Pano ile Özet | Aynı sayı biri ▼, öteki ▲ | Panoda iki kıyas birden |
| Giriş | Ne üreteceği görünmüyordu | Önce/sonra örneği, üç iş, yapıştırma, üç örnek veri |

## 22 Aralık 2026, ikinci tur: ürünü ayıran şey
Piyasaya bakıldı: Copilot ve benzerleri temiz tablo ister, bulut araçları dosyayı sunucuya yükler. Boşluk iki yerdeydi: **raporu olduğu gibi okumak** ve **raporun doğruluğunu denetlemek**.

| Bulgu / eksik | Önce | Sonra |
| --- | --- | --- |
| TL ve USD aynı sütunda | Birlikte toplanıyordu, uyarı yoktu | En çok satırı olan para birimiyle açılır, düğmeyle değişir; süzgeç kalkarsa uyarır |
| Bir sayfada iki tablo | Tek tablo sanılıyordu, "Sorun bulunmadı" yazıyordu | Ayrılır, özetin üstünden geçilir |
| Her ay ayrı sayfada | Yalnız ilk sayfa seçiliydi | Hepsi seçili gelir, sayfa adı dönem olur |
| Anket | Yalnız kayıt sayısı | Soru soru ortalama |
| "Hafta 36", 1..31 | Her hafta ayrı kart | Dönem |
| Rapordaki toplamlar | Yalnız atlanıyordu | Denetlenir, nedeni yazılır |
| 300 bin satır | 10 sn | 4,5 sn (`fold` sonuçları bellekte tutulur) |

**Denetim neden güvenilir?** Yanlış alarm güveni bitirir. Bu yüzden: hiçbir sütun tutmuyorsa hüküm verilmez (toplamın neyi topladığı yanlış anlaşılmış olabilir), ortalama ya da en büyük değer yazılmış satır toplam sayılmaz, fark %50'yi aşarsa susulur. `html/test/denetim.js` 600 rastgele doğru raporda sıfır yanlış alarm, eklenen her hatada doğru satır ister. İlk gerçek bulgusu bizim kendi test dosyamızdı (`plan_fiili.xlsx`, ara toplamlar gerçekten yanlıştı).

**Neden uyarı yöneticinin çıktısına girmiyor?** Tutmayan toplam, raporu hazırlayanın düzelteceği bir iştir. Hepsi tutuyorsa kopyalanan metne "karşılaştırıldı, tutuyor" yazılır.

## 22 Aralık 2026, üçüncü tur: internetteki 621 gerçek dosya
İnternetten indirilen gerçek Excel dosyalarıyla denendi: 383 Enron iş kitabı (mahkeme kayıtlarıyla yayımlanan şirket dosyaları), 170 data.gov dosyası, 62 başka örnek (Nijerya hazine ödemeleri, İngiltere tarım sayımları, veri temizleme örnekleri) ve 6 seçme rapor (illere göre kredi, protestolu senet, TOBB kapasite, ABD bütçe gelir tahmini, sigorta şirketi sürdürülebilirlik tablosu, uluslararası öğrenci sayıları). Dosyalar depoya konmadı (Enron kitaplarında kişisel bilgi var); düzenleri `html/test/gercek/` altında uydurma sayılarla yeniden kuruldu.

| Bulgu | Önce | Sonra |
| --- | --- | --- |
| Bölge satırı + altındaki iller | Kredi 34,8 milyar (doğrusu 21,9), senet 10,1 milyar (doğrusu 5,6) | Üst satır, sayısından tanınır ve çıkarılır; adı "Grup" kırılımı olur |
| Sağdaki notta "total" sözcüğü | Satır veriden düşüyor, 60'tan çok dosyada yanlış "tutmuyor" uyarısı | Toplam sözcüğü satırın ilk sayısından önce aranır |
| "Total Mainline Expansion" gibi bölüm toplamları | Kalem sayılıyor, tutar katlanıyordu | Sayılar doğrularsa toplamdır |
| ABD gelir tablosu | 2034 için okunamıyordu | 572.783: dosyanın kendi toplamıyla aynı |
| Rapor ölçütü satırları ("Created Date:") | Başlık sanılıyordu | Atlanır |
| "Old Rank, SF altında" | Saçma stok uyarısı | Eşik ve stok için sütun adı da uymalı |
| Değeri yazılmamış son ay | Manşet 0 ya da — | Değer olan son dönem |
| "Değişimin en büyük kaynağı" | Toplam artarken düşen grup yazılabiliyordu | Değişimle aynı yöndeki en büyük katkı |

Sonuç: 383 iş kitabında önceki sürümün verdiği 256 "tutmuyor" uyarısının hepsi yanlıştı ve asıl hataları kaçırıyordu; şimdi 5 dosyada 8 uyarı var, satırlarla tek tek karşılaştırıldı ve doğru. Doğrulanan toplam sayısı 889'dan 2.911'e çıktı. Yakalanan gerçek hatalar: bir boru hattı projesinin maliyet toplamı ilk kalemi (29,66 milyon $) atlamış; bir kamu raporunda bir sütun toplamı 29.912 eksik yazılmış.

**Üst satır nasıl tanınıyor?** Bir satır, hemen altındaki en az iki satırın toplamına bütün sayı sütunlarında eşitse adaydır. Tek tük rastlantı elensin diye satırların en az %60'ının böyle gruplarda olması istenir. 500 rastgele düz tabloda sıfır yanlış, 300 rastgele hiyerarşide sıfır kaçan (`html/test/gercek.js`).

**Ders:** Kendi ürettiğimiz testler kendi varsayımlarımızı taşır. 600 rastgele raporda sıfır yanlış alarm veren denetim, gerçek dosyalarda 60'tan çok dosyada yanıldı; çünkü üretici hiç yan not yazmıyordu.

## 22 Aralık 2026, dördüncü tur: gerçek Excel (Microsoft 365, Windows 11)
| Denenen | Sonuç |
| --- | --- |
| `Otopano.bas` içe aktarma, derleme, `Otopano_Kur`, eski sürümün üstüne kurma | Çalıştı, ~20 sn |
| Şerit, Türkçe / English düğmesi | Etiketlerin hepsi hemen değişti |
| Aylar yan yana rapor | Ekim 1.820.000, toplam 18.391.000: dosyayla aynı; kullanıcının sayfası değişmedi |
| Bölge ve il satırları | 4 üst satır çıkarıldı; 139.231 ve 98.876 doğru |
| Yanlış toplamlı rapor | İki hata da nedeniyle söylendi |
| Süzgeç, dönem değiştirme, Satırları göster | Elle hesapla aynı |
| 5.000 satır | **Önce 194 sn, sonra 4,6 sn** (+ özetin kurulması 6 sn) |
| 50.000 satır | **Önce 20 dakikada bitmedi, Excel yanıt vermedi; sonra 85 sn**, sonuç doğru (7.109.335) |

**Yavaşlığın nedeni ne çıktı?** Önce Dictionary'nin yavaş olduğu sanıldı; ölçülünce değildi (arama 2,3 µs). Her aramadan önce türü soran `TypeName(m)`, Dictionary için tek çağrıda 470 µs sürüyordu ve arama başına bir kez çağrılıyordu. Tür artık bir kez belirlenip `mColl` bayrağında tutulur. LibreOffice'te Dictionary olmadığı için hiçbir test bunu göremezdi. **Ders:** yavaş yeri tahminle değil adım adım süre yazdırarak bul.

## Kararlar ve nedenleri
- **Rapor biçimi kuralları iki dilde ayrı yazılır (JS ve VBA).** Ortak çekirdek mümkün değil: eklenti internetsiz, kurulumsuz VBA. Bedeli: kural değişince iki dosya birlikte değişir. Korunması: aynı altı dosya iki tarafta da denenir (`html/test/rapor.js`, `excel/test/ar/runduz.py`); beklenen sayılar programdan bağımsız hesaplanır (`rapor_beklenen.py`).
- **Birleşik hücrede sayı yayılmaz, yalnız metin yayılır.** Sayı yayılsaydı toplam katlanırdı.
- **Boş bırakılan tekrar, ancak sütunun en az %45'i boşsa ve her değer bir kez geçiyorsa doldurulur.** Yoksa eksik ürün kodlarına yanlış kod yazılırdı.
- **Raporda olmayan ay sıfır sayılmaz.** Yan yana tabloda yazmayan ay yoktur; işlem listesinde kaydı olmayan ay ise sıfırdır.
- **Satır toplamı sütunu alınmaz.** Her aya tekrar yazılır ve toplam katlanır.

## Bilinen sınırlar
- 50 bin satırlık listede özet gerçek Excel'de yaklaşık 1,5 dakika sürer (tarayıcı 300 bin satırı 4,5 saniyede açar).
- Yan yana duran öğretim yılı başlıkları (2022/23 | 2023/24) iki sürümde de satıra çevrilmez; sütun olarak alt alta yazılmışsa çevrilir.
- Eklentinin gösterge tablosunda küçük seyir çizgisi yoktur; bu dönem, kıyas, fark ve değişim yazar.
- Satırları farklı ölçüler olan tabloda (ekili alan, hayvan sayısı) genel toplam anlam taşımaz; program bunu ancak adlardan sezebilir.
- Aynı projenin seçenekleri ayrı sayfalardaysa birleştirilir; tek seçenek için öteki sayfaların işareti kaldırılmalıdır.
- "(düz)" sayfası o anki verinin fotoğrafıdır: rapor sayfası değişince komut yeniden çalıştırılır.
- Denetim, süzülmüş ya da gizlenmiş satırları dışarıda bırakan ALTTOPLAM formülünü ayırt edemez; o durumda "tutmuyor" diyebilir.
- Eklentide bir sayfadaki tablolardan yalnız seçili hücrenin bulunduğu özetlenir.
- Eklenti dosyası (.xlam) ilk kez Excel içinde üretilir; hazır .xlam gerçek Excel denemesinden sonra pakete girer.

## İngilizce sürüm gerçek dosyalarla (22 Aralık 2026)
120 gerçek dosya İngilizce (ABD) tarayıcıda açıldı; 35'inin panosu iki dilde indirilip sayı sayı karşılaştırıldı. Bulunan ve düzeltilenler:
- **Tarih sırası:** "1/1/2024, 2/1/2024 … 12/1/2024" ABD'de aylık listedir; program 1–12 Ocak sanıyordu. Artık hep aynı kalan parça gün sayılır; sonra öbür tarih sütunlarına, en son bilgisayarın diline bakılır. Sıra sütun tipinden de değiştirilebilir. Aynı kural eklentide var.
- **İnen dosyalar:** İngilizcede "temiz veri" CSV'si noktalı virgül ve ondalık virgülle, panonun Excel'i Türkçe başlıklarla iniyordu. Artık CSV virgül ayraçlı, Excel baştan sona İngilizce.
- **Tarih yazımı:** İngilizcede 03/05/2001 yerine "3 May 2001" yazılır; ABD'li ile İngiliz farklı okuyordu.
- Test: `html/test/ingilizce.js`; eklentide `OZEN=1 excel/test/ar/runduz.py`.

## Büyük dosya (23 Aralık 2026)
254.133 satırlık gerçek satış dosyasında "Medyan … bazında" çubukları, eğilim çizgili dağılım, yoğunluk eğrisi ve iki dönüştürme aracı hiç çalışmıyordu.
- **Kök neden:** `Math.max(...dizi)` ve `push(...dizi)` her satırı ayrı bağımsız değişken yapar; 125-130 bin elemandan sonra tarayıcının çağrı yığını taşar. Küçük örneklerle görünmez.
- **Çözüm:** `enBuyuk`, `enKucuk`, `hepsiniEkle` (`html/src/data.js`) dizi üzerinde döngüyle çalışır. Yeni kodda satır sayısı kadar büyüyen dizi yayılmaz.
- **Numara sütunları:** InvoiceNo, CustomerID gibi bitişik başlıklar sözcüklerine ayrılmadığı için ölçü sayılıp toplanıyordu. Kural iki sürümde de düzeltildi.
- Test: `html/test/buyuk_veri.js` (150 bin satır, bütün grafik önerileri, 114 araç, toplam ve medyan bağımsız hesapla).

## Satış dosyası durum listesi sanılıyordu (23 Aralık 2026)
Eklenti gerçek Excel'de 84.711 satırlık İngiltere satışıyla (Kasım 2011) denendi. Özet "toplam Amount −20,5, 3 kalem" yazdı; dosyanın toplamı 1.461.756,25.
- **Kök neden:** "Durum listesi" (stok sayımı gibi) yalnız iki sayıya bakılarak tanınıyordu: gün başına satır ile kalem sayısı birbirine yakın mı? Bu dosyada 26 günde günlük ortalama 3.258 satır, 3.462 fatura var; rastlantıyla tuttu. "StockCode" başlığı da stok sayıldı. Durum listesinde yalnız son rapor tarihi toplanır, tarih saatli olduğu için son dakikanın 3 satırı kaldı. Tür kararı tarayıcı sürümünde de yanlıştı.
- **Çözüm:** Durum listesinde her kalem bir günde en çok bir kez yazılır. Farklı (gün, kalem) çifti satırların en az %90'ı değilse dosya durum listesi değildir (`OzSnap`, `snap`). Eklentide saatli sayımda gün karşılaştırılır, saat değil.
- **Test:** `satis_fatura.xlsx` ve `stok_saatli.xlsx`, iki sürümde; eski kodda kırmızıydı.

## Özet neyi topluyor? (23 Aralık 2026)
Satış dosyasındaki hatadan sonra Kesit derslerinin 34 veri dosyası (en büyüğü 116.517 satır) açıldı; bu kez sütun toplamına değil özetin seçtiği ana ölçüye bakıldı. Toplama doğruydu, toplanan şey anlamsızdı:

| Dosya | Ekranda yazan | Şimdi |
|---|---|---|
| Bisiklet taşıma | from_station toplamı 58,5 bin | 1.956 kayıt |
| Web olayları | Saat toplamı 3.129 | 266 kayıt |
| Yemek müşterileri | referred_by toplamı 1.988 | 16 kayıt |
| Sipariş satırları | birim fiyat ana ölçü | adet; birim fiyat ortalama |
| Banka müşterileri | "stok", doğum tarihi "180 günden eski" | liste, risk puanı ortalama 5,38 |

- **Kurallar:** `station`, `istasyon`, `..._by` ile biten tam sayı bir kayda işaret eder. `Saat` 0-24 arasında ve en az 12 farklı değerliyse günün saatidir. Birim fiyat ve birim maliyet ortalanır. Doğum tarihi olay tarihi sayılmaz. İki tarih varsa satırların sıralı olduğu seçilir (başlangıç, bitiş değil).
- **Eklenti farkı:** "Kıdem (Yıl)" eklentide dönem sayılıyordu, tarayıcıda ölçü. `DimFits` ile eşitlendi.
- **Açık kalan:** İki tarihli ve tarihe göre dizilmemiş satış tablosu (Kesit `Satislar.csv`) liste olarak özetleniyor: toplamlar doğru, eğilim grafiği yok. Tarihi elle seçince gelir.
- **Test:** `yolculuk.xlsx`, `musteri.xlsx`, iki sürümde.

## Yarım hafta (23 Aralık 2026)
116.517 satırlık yolculuk dosyası gerçek Excel'de açılınca özet "önceki haftaya göre %8,2 düşük" yazdı. Son haftanın pazarı dosyada yoktu: 6 gün, 7 günle karşılaştırılıyordu. Günlük ortalama gerçekte 44,7 binden 47,8 bine çıkmıştı.
- **Neden:** Pazar kapalı işletmeler için bir gün eksik haftaya hoşgörü vardı. Hafta sonu hiç çalışılmayan veride ise tam tersi oluyordu: cuma biten tam hafta atlanıyordu.
- **Çözüm:** Eksik gün takvimden değil veriden sayılır. Bir hafta günü önceki haftaların en az %70'inde doluysa çalışma günüdür; son haftada o gün eksikse hafta yarımdır ve özet bir önceki haftadan kurulur (`weekGap`, `OzWeekGap`).
- **Test:** `pazarsiz_hafta.xlsx`, `hafta_ici.xlsx`.

## Hata hücresi ve başlıksız liste (23 Aralık 2026)
Portföy denetiminde iki sessiz yanlış çıktı. İki tutarı #YOK ve #BAŞV! olan raporda "Sorun bulunmadı" yazıyor, toplam 1.500 eksik çıkıyordu. Başlıksız 59 satırlık listede tarayıcı 59, eklenti 58 satır sayıyordu.
- **Hata hücresi:** Değer boş kalır ama hangi sütunda, hangi satırda olduğu özetin üstünde ve Veri kontrolünde yazar. Eklenti düz tablo kurarken bu hücreleri boş bırakır, özetin kaynak satırına "Toplam eksik" ekler.
- **Başlıksız liste:** Eklenti, başlık sandığı satırı alttaki satırlarla karşılaştırır (`DzNoHead`). Sayı sütununda sayı, kod sütununda aynı kalıpta kod varsa o satır veridir.
- **Sınır:** LibreOffice hata hücresini 0 olarak verdiği için eklentinin hata denetimi testte hücrenin yazısından yapılır. Gerçek Excel'de elle denenmeli.
- **Test:** `basliksiz.xlsx`, `hata_hucresi.xlsx`, iki sürümde.

## DÜŞEYARA ile gelen tarih ve yakın milyonlar (24 Aralık 2026)

**Belirti.** Formül aracı açılınca ilk önerilen sütun tarihti, önizlemede 45.823 yazıyordu. İnen Excel'de de yeni sütun Genel biçimliydi.

**İçeride ne oluyor?** Excel'de tarih bir sayıdır: 45.823, 1899 sonundan bu yana geçen gün. Onu 15.06.2025 gösteren hücrenin biçimidir. DÜŞEYARA değeri getirir, biçimi getirmez. Depoda benzetmesi: koliyi raftan alıp etiketini rafta bırakmak.

```js
// Yanlış: yalnız değer
return { header: p.ret, … }
// Doğru: biçim kaynağından gelir (html/src/fx.js)
return { header: p.ret, numFmt: ret.type === 'date' ? 'dd.mm.yyyy' : ret.numFmt || '', … }
```

Eklentide aynı hata vardı. `LookupFmt` ilk dolu hücreye bakar, tarihse biçimini yeni sütuna verir. Üç komut kullanır: DÜŞEYARA, ÇAPRAZARA ve birden çok sütun getirme.

**Milyonlar.** `ozHane` grafikteki değerleri tek ondalıkla yazar; iki farklı değer aynı yazıya düşüyorsa kart, cümle, grafik ve inen Excel iki ondalığa geçer. Eklentinin özeti hâlâ tek ondalık yazar **(açık fark)**.

**Arşiv.** Tarayıcı deponun dolduğunu işlem kapanırken söyler. `arsKv` isteğin başarısını yeterli sayıyordu; arşiv yazılmadan "yazıldı" sanılıyordu. Artık işlemin kapanması beklenir.

**Kendin dene:**

```
cd html && node test/tarih_ve_etiket.js          → TAMAM
/usr/bin/python3 excel/test/ar/duseyara.py       → getirilen tarih tarih görünüyor (02.10.2025)
```

## Tarayıcıda olup eklentide olmayan dört okuma (24 Aralık 2026, 1.2.0)
| Rapor böyleyse | Eklenti ne yapar | Kod (`excel/src/Otoduz.vba`) |
|---|---|---|
| Kalem adları her düzeyde ayrı, başlıksız sütunda | Tek "Kalem" sütununda toplar | `DzIndent` |
| Dönem "2023/24" diye yazılı | Başladığı yılın tarihine çevirir; yapışmış dipnot numarasını tanır | `DzSchoolCols` |
| Süre "7:30" metni ya da saat biçimli hücre | Dakikaya çevirir; "Başlangıç saati" gibi günün saatine dokunmaz | `DzDurations` |
| Her satır ayrı bir ölçü (gelir, gider, oran) | Satırları toplamaz: biri seçili gelir, "Tümü" seçeneği yoktur, altta hepsinin tablosu durur | `DzIndicator`, `OzIndTable` |

**Neden para birimi süzgeci kullanıldı?** "Yalnız biri seçili gelsin, hepsi toplanmasın" kuralı para birimleri için zaten vardı (`oCur`). Gösterge aynı yolu kullanır; ikinci bir süzgeç düzeni yazılmadı. İşareti başlıktaki "(gösterge)" sözcüğü taşır, bu yüzden düz sayfadan özet yeniden kurulunca da tanınır.

**Doğrulama:** `html/test/gercek` içindeki dört dosya iki sürümde de açılır; beklenen sayılar dosyayı üreten kodda ayrı hesaplanır. Gerçek Excel'de henüz denenmedi.

## Sürüm, web–eklenti eşitliği ve ana kart (24 Aralık 2026, 1.1.0)

- **Sürüm görünür (OTO-05).** Dosya elden ele geziyor; eski kopyayı kullanan bunu bilemiyordu. Sürüm ve tarih tek yerde durur: `html/package.json`. Derleme ikisini web'de Diğer menüsüne, eklentide "Diğer araçlar" grubuna yazar. `dist` değişip sürüm artmazsa CI durur. **Doğrulanmadı:** şerit yazısı gerçek Excel'de görülmedi, yalnız üretilen XML denetlendi.
- **Yeni sürüm var mı? (1.2.0).** Şeritteki sürüm yazısının yanındaki düğme sizdeki numarayı söyler ve sürümler sayfasını tarayıcıda açar. Eklenti kendisi internete bakmaz: ağa çıkan makro kurumun güvenlik yazılımına takılabilir. Düğmenin şeritte olduğunu `excel/test/ar/serit_kontrol.py` sınar; tıklamanın kendisi gerçek Excel'de elle denenir.
- **İki sürüm aynı sayıyı söylüyor mu (OTO-04)?** Kurallar iki dilde ayrı yazılı; biri değişip öteki unutulabilir. `html/test/oz/esit_beklenen.json` ortak hakemdir: `esit_ozet.js` web'i, `esit_ozet.py` LibreOffice'teki eklentiyi aynı altı dosyayla ona karşılaştırır. Beklenen dosya yalnız programın çıktısı olmasın diye Ekim toplamı ham dosyadan ayrıca toplanır. Eklenti betiklerindeki başka makineye ait yollar kalktı; `runkat.py` bugünkü LibreOffice'i çökertiyor, `runkat2.py` 5 dakikada bitmiyor, ikisi CI'da değil.
- **Ana kart.** Pano'da "₺333,7 bin" 1280 pikselde üç satıra bölünüyordu. *İlk bakışta* yazı büyük görünüyordu; *gerçekte* açılış sayfası için sonradan yazılan `.hero` kuralı aynı adı taşıyan karta da uyuyor, kartı iki sütuna bölüyordu. Yazı küçültülmedi, açılış sınıfının adı değişti.
- **Telefonda menü.** Diğer ve Dışa aktar menüleri düğmenin yerine göre ekranın solundan taşıyordu; artık satırın içinde açılır.
- **Test:** `html/test/surum_ve_kart.js`, `html/test/esit_ozet.js`, `excel/test/ar/esit_ozet.py`, `serit_kontrol.py`, `runlam.py`.

## "Bu sayı toplanır mı?" (25 Aralık 2026, 1.3.0)

**Ne oldu:** Programın görmediği dosyalarda özetin başlığı sicil numaralarının, banka bakiyesinin, sayaç endeksinin, sınav notlarının toplamı oldu. 280 üretilmiş dosyanın 131'inde ana sayı yanlıştı; çoğunda veri kontrolü "Sorun bulunmadı" diyordu.

**İlk bakışta** sorun "kimlik sütununu tanımıyor" gibi duruyordu. **Gerçekte** üç karar aynı yere çıkıyordu:

| Karar | Eski hâli | Neden yanlış |
|---|---|---|
| Ana sayı | Toplamı en büyük olan sütun | Bakiye, endeks, posta kodu ve sicil doğası gereği en büyük sayılardır |
| Toplanmaz mı | Başlıktaki sözcük (`NONADD_PREFIX`) | "Not", "Bakiye", "Endeks" listede yoktu; liste hiç bitmez, "Sütun 1" başlığında işe yaramaz |
| Kimlik mi | 8+ haneli ya da sıralı ve tekrarsız numara | Her satırda tekrar eden 5 haneli sicil ölçü sayılıyordu |

Dördüncüsü test: 621 gerçek dosya "okuyabiliyor mu" diye denenmişti. Dosyaların doğrusu elde olmadığı için "doğru sayıyı mı seçti" hiç ölçülmemişti.

**Ne değişti:** `html/src/data.js › meaningPass`. Sütunlar tek tek okunduktan sonra birbirine bakılarak sınanır. Başlık yalnız veto eder (adı açıkça ölçü diyen sütun numara sayılmaz), kararı değer verir:

| Soru | Değerdeki işaret | Sonuç | Örnek |
|---|---|---|---|
| Kimlik mi? | Tam sayı, bir metin sütunuyla birebir eşleşiyor | kimlik | her sicil tek operatör |
| Kod mu? | Tekrar eden, aralıklı, hep aynı uzunlukta tam sayı | kimlik ya da kırılım | müşteri no, arıza kodu, posta kodu |
| Yıl mı? | Bütün değerler 1900 ile 2100 arasında | kırılım | doğum yılı, basım yılı |
| Birikimli mi? | Satır = önceki satır + başka sütun; ya da aynı sayaçta hep artıyor | ortalama, ana sayı olmaz | bakiye, endeks, km sayacı |
| Kırılımın özelliği mi? | Bir kırılımın her değerinde hep aynı | ortalama | her sürecin hedef hızı |
| Puan mı? | 0 ile 10 arası tam sayı, adı adet demiyor | ortalama (emin değil) | memnuniyet, değerlendirme |

Her karar "Veriyi düzelt › Veri kontrolü"nde nedeniyle yazılır ("Sicil: her değeri tek bir Operatör değerine karşılık geliyor; numara sayıldı, toplanmadı"). Pano ile özet arasındaki bir tutarsızlık da kapandı: pano boy, kilo ve fiyatın ortalamasını alırken özet topluyordu.

**Ölçüm** (`html/test/rastgele`, ana sayısı yanlış olan dosya):

| Küme | 1.2.0 | Sonra |
|---|---|---|
| 160 dosya, 16 tür (kurallar bunlara bakılarak yazıldı) | 61 | 12 |
| Aynı türlerin yeni 80 dosyası | 31 | 7 |
| Hiç bakılmayan 4 tür, 40 dosya | 39 | 16 |

Önce doğru olup sonra yanlışa dönen dosya yok. Deponun 13 ekran testi geçiyor. 190 bin satırda açılış 15 saniyeden 19 saniyeye çıktı.

**Neden sıfır değil:** Kalan 35 dosyanın 17'si 60 satırdan küçük (kanıt az). Gerisi değerden ayırt edilemeyen sayılar: oda, dolap ve raf numarası (1 ile 400 arası, tekrar eden tam sayı) bir adet sütunundan farksız görünür; bekleme süresi toplanır mı ortalaması mı alınır, sayının kendisi söylemez. Bunların çözümü yeni kural değil sorudur.

**Karar (kullanıcı, 25 Aralık 2026):** Program eminse yapar ve "doğru mu?" diye sorar; emin değilse özeti kurmadan önce sorar. Sözcük listesini uzatmak yol değildir.

**Düşünülüp seçilmeyenler:** sözcük listesini uzatmak (başlıksız dosyada işlemez); her dosyada sormak ("birkaç dakikada özet" sözünü bozar); yapay zekâya sordurmak (veri dışarı çıkar, sonuç her seferinde aynı olmaz).

### Emin değilse sorar, eminse "doğru mu?" der (aynı gün, ikinci tur)

Kullanıcının kararı koda şöyle girdi (`html/src/ozet.js › ozRoles` içindeki `conf`, `ozAskMain`, `ozConfirmLine`):

| Durum | Program ne yapar |
|---|---|
| Ad açıkça ölçü diyor (tutar, adet, ciro) ya da değer kanıt veriyor (tutar = adet × fiyat, plan çifti, başka bir ölçüyle birlikte artıp azalıyor) | Özeti kurar; altında "Ana sayı olarak Tutar toplamını aldım. Doğru mu?" satırı durur |
| Tam sayı ve adı bir şey söylemiyor (oda, sprint) | Özeti kurmadan sorar: adaylar, örnek değerleri, toplamı ve ortalaması; "Topla", "Ortalamasını al", "Kayıtları say" |
| Birden çok aday var, ad ipucu vermiyor | Sorar |
| Süre (bekleme, duruş) | Toplam mı ortalama mı diye sorar |

**Önizleme (kullanıcının fikri):** her adayın altında "Özet şöyle başlar: …" cümlesi durur. Kullanıcı soyut bir soruya cevap vermez; "Oda 78,2 bin, önceki haftaya göre %0,2 düşük" cümlesini görüp yanlış olduğunu tanır. Önizleme için seçim geçici yazılır, model kurulur, geri alınır (`ozAskMain › prev`); 60 bin satırın üstünde yalnız ilk iki aday önizlenir (187 bin satırda soru ekranı 8,8 sn). Seçimden sonra "Ana sayı senin seçimin: … Başka sayı seç" satırı adaylara geri döndürür.

**Satır örneği:** sorunun başında dosyadan üç gerçek satır durur, aday sütunlar koyu. Sayının ne olduğunu en hızlı anlatan şey satırın içindeki yeridir: tarih ve hekimin yanında duran 368'i gören "bu oda numarası" der. Önce küçük seyir çizgisi denendi ve bırakıldı: bütün adayların çizgisi aynı çıktı, çünkü haftalık toplamı kayıt sayısı sürüklüyor; çizgi yanlış adayı doğrusundan ayırmıyordu. **Kalabalık:** aday üçten çoksa ilk ikisi açık gelir, gerisi "Öteki adaylar (n)" altında kapalıdır; "Hiçbiri" hep görünür. Telefonda ekran aday sayısından bağımsız yaklaşık 850 piksel.

Seçim aynı sütun yapısındaki dosyada hatırlanır (özetteki öteki düzeltmelerle aynı kayıt), bir daha sorulmaz.

### Çok tablo (kullanıcının sorusu: "onlarca tablo olan yerde nasıl olacak?")

12 aynı yapıda, 12 farklı yapıda ve 60 farklı yapıda sayfası olan üç dosyayla denendi:

| Durum | Ne oluyor |
|---|---|
| Aynı yapıda sayfalar (her ay bir sayfa) | Tek tabloya birleşir, soru bir kez sorulur |
| Farklı yapıda tablolar | Her biri ayrı pano; soru yalnız o tabloya bakılınca çıkar, seçim öteki tabloya taşınmaz, geri dönünce hatırlanır |
| Aynı adlı sütun başka tabloda ya da dosyada | Sorulmaz: karar sütun adına göre de saklanır (`ozplus.js › ozColLearn`, `ozRoles › knownAgg`) |

**Sütun adına göre hatırlama neden yalnız olumlu seçimde:** "Tutar toplanır" her yerde doğrudur. "Kayıtları say" ise o sütunların hiçbir yerde ölçü olmadığını söylemez, yalnız bu raporda sayı istenmediğini söyler; o yüzden yalnız o tablonun kaydında kalır. Hatırlanan sütunla kurulan özetin altında "Bu sütun adı için daha önce böyle seçmiştin" yazar; "Başka sayı seç" ve "Hatırlananları unut" yanındadır. Saklanan şey yalnız sütun adı ve hesap türüdür, satır değil; en çok 500 ad tutulur.

**Pano adı:** "Pano A … Pano G45" yerine sayfa adı ("Randevu · A"); liste dosyadaki sayfa sırasıyla gelir. Birleşik grupta "12 tablo: Ocak – Aralık". **Açık kalan:** kenar çubuğunda her tablonun yanındaki harf kutusu duruyor (60 tabloda 71 açılır kutu); aranabilir tek liste yapılmadı. Toplu cevap ekranı düşünüldü, yapılmadı: kimse 60 satırlık formu doldurmaz.

**Bedeli:** 280 deneme dosyasının 108'inde ilk açılışta soru çıkıyor; bunların 77'sinde programın tahmini zaten doğruydu. Karşılığında sormadan yanlış sayı gösterdiği dosya 131'den 4'e indi. (Bu dosyaları biz ürettik; gerçek açık veride oran çok daha yüksek çıktı, aşağıdaki "Gerçek açık veriyle ölçüm" bölümüne bak.) Deponun kendi 72 test dosyasında (gerçek raporlara daha yakın) 10'unda soruyor.

| | 1.2.0 | Değerden sınama | + soru |
|---|---|---|---|
| Sormadan yanlış ana sayı (280 dosya) | 131 | 35 | 4 |
| İlk açılışta soru | 0 | 0 | 108 |

### Değişim verinin kendi oynamasına göre tartılır

Sabit satır eşiği yok (kullanıcı: "verinin niteliğine ve hacmine göre değişir"). `ozModelZaman › sig`:

- **Yeterli dönem varsa** oynama dönemlerden ölçülür: önceki değişimlerin kendi ortancasından sapması. Her ay %5 büyüyen seri oynak sayılmaz; ±%25 gidip gelen seri sayılır.
- **Dönem azsa** satırlardan kestirilir: az ve dağınık satırın toplamı kendiliğinden oynar. Satırı zaten özet olan tabloda (ayın ilk gününe yazılmış) bu yapılmaz.
- **Değişim olağan oynamanın içindeyse** yüzde yazılır ama renksizdir ve yanında "Bu, verinin olağan oynaması içinde (±%18)" notu durur. İlk tasarımda yüzde hiç yazılmayacaktı; vazgeçildi, çünkü toplam bir tahmin değil gerçektir ve eklentiyle aynı sayıyı göstermek gerekir.
- **Dönem başına kayıt çok azsa** kıyas hiç kurulmaz: "19.12.2026 döneminde 2, 18.12.2026 döneminde 3 kayıt var; karşılaştırma için az." "Ne değişti" ve "Dikkat edilecekler" de boş kalır.

**Sınırı:** oynaklık yalnız geçmişe bakar; bayram haftası gibi beklenen sıçramayı bilemez.

**Test:** `html/test/soru.js` (9 denetim; dosyaları kendisi üretir). İlk koşusunda iki hata yakaladı: "Kayıtları say" denince program yine kendi seçtiği sütunu topluyordu; 6 günde 14 satırlık dosyada kıyas kurulmaya devam ediyordu.

### Eklentiye taşıma (aynı gün, 1.3.0)

Kullanıcının kuralı: iki ürün aynı davranır. Taşınanlar (`excel/src/Otooz.vba`):

| Tarayıcı | Eklenti | Not |
|---|---|---|
| `meaningPass` | `OzMeaning`, `OzDep`, `OzChain`, `OzRising`, `OzLenAll` | Kurallar ve eşikler birebir; kararlar önce toplanır sonra uygulanır |
| `conf` | `OzRoles` sonunda `oConfWhy` | Aynı dört neden (tam sayı, çok aday, az satır, süre) |
| `ozAskMain` | `OzAskMain` | Excel'in metin kutusu: her aday iki satır (tahmin edilen hesap önce), 0 = kayıtları say. "Şöyle okudu" onayının yerine geçer, iki pencere üst üste açılmaz |
| `ozColLearn` | `OzColLearn`, `OzColMem` | Kayıt defterinde `sutun.<ad>` |
| `sig` (olağan oynama, az kayıt) | `OzSwing`, `OzMedian` | Az kayıtta kıyas kurulmaz; oynama notu cümleye eklenir |

**Bilinen farklar (platformdan):**
- Eklentide soru bir metin kutusudur: önizleme cümlesi ve üç satırlık örnek tablo yok, adayların örnek değerleri, toplamı ve ortalaması var; en çok üç aday.
- Eklentide "kayıtları say" seçimi hatırlanmaz (tarayıcıda aynı yapıdaki dosyada hatırlanır); olumlu seçim iki üründe de sütun adıyla hatırlanır.
- Ölçüsüz tabloda eklenti dönem kıyası kurmaz, liste özeti verir (1.2.0'da da böyleydi).
- Eklentide oynama notu ve "az kayıt" kararı özet kurulduğu andaki veriyle yazılır; sarı süzgeç değişince yeniden hesaplanmaz. Tarayıcıda her süzgeçte yeniden hesaplanır.
- Eklentide kartın rengi olağan oynamada nötrleşmez.

**Taşırken bulunan hata:** "Kayıtları say" denince ana sayı kalkıyor ama Oda yan kartta yine toplanıyordu; iki üründe de düzeltildi (`noNum`, `oForceCount`). Yalnız bu daldaydı, yayımlanmamıştı.

**Ortak test:** `html/test/oz/anlam_uret.py` sekiz dosya ve `anlam_beklenen.json` üretir; beklenen sayılar (son ayın toplamı, olağan oynama bandı ±%58,8) programdan bağımsız hesaplanır. Tarayıcıyı `html/test/anlam_esit.js`, eklentiyi `excel/test/ar/anlam.py` (LibreOffice) aynı dosyaya karşı sınar; biri değişip öteki unutulursa biri kırmızı olur. İkisi de CI'da.

**Doğrulanmadı:** gerçek Excel. Soru kutusunun görünüşü, uzun metnin kutuya sığması, kayıt defterine yazma ve büyük dosyada `OzMeaning`'in süresi yalnız Windows'ta görülür (LibreOffice'te kayıt defteri yoktur, oturum içi yedeğe düşer).

**Sırada:** (1) gerçek Excel denemesi, (2) rastgele denemenin küçültülüp CI'ya bağlanması, (3) az değerli sayıların (ücret: 0, 350, 600, 950) kırılım okunup aday listesine girmemesi, (4) yazım hatalı ileri tarih, (5) anket dosyasında puan sütunlarının yalnız ikisinin satıra çevrilmesi, (6) kenar çubuğundaki harf kutuları.

**Burada bir test daha yapalım:** Deneme dosyaları üretilmiş veridir. Aynı ölçüm, doğrusu elle işaretlenmiş 20-30 gerçek dosyayla tekrarlanmalı.

**Mülakat sorusu:** "Testlerin hepsi geçerken ürün neden yanlış sayı gösterdi?" Çünkü testler çıktının biçimini ve okunabilirliği ölçüyordu, anlamını değil. Anlamı ölçmek için doğrusu bilinen veri gerekir; o yüzden dosyalar doğrusuyla birlikte üretildi ve kurallar bir kümeye bakılarak yazılıp bakılmayan ikinci kümede ölçüldü.

## Gerçek açık veriyle ölçüm: 98 dosya, sekiz alan (25 Aralık 2026)

**Neden yapıldı.** Aynı gün "280 dosyada sormadan yanlış 4" demiştik; o dosyaları biz üretmiştik. Kullanıcı önden hazırlık istedi: fazla büyük, fazla karmaşık, farklı türde gerçek dosyalar (banka, sigorta, istihdam, hastane, depo, üretim, kalite ve akla gelmeyecek alanlar).

**Sonuç.** 98 gerçek dosyada program 25'inde sormadan yanlış sayı gösterdi (%26), 25'inde sordu, 18'i tartışılır, 30'u doğru. Üretilmiş dosyalardaki %1,4 gerçek veride %26 oldu. Ayrıntı, neden dökümü ve yeniden koşma: `html/test/acik_veri/OKU.md`; dosya dosya karar: `hakem.tsv`.

| Ne sağlam çıktı | Ne çıkmadı |
|---|---|
| 98 dosyanın hepsi açıldı, çökme yok; 2,5 milyon satır 74 sn | Ölçüm ve oranların toplanması (basınç, ücret, yüzdelik) |
| 1.147 sütunluk dosya 7 sn | Başlıksız dosyada numara sütunları |
| 129 sıra dışı Excel: 116 açıldı, 13 açık iletiyle reddedildi | Birikimli ve stok değerler ("2,42 milyar vaka") |
| Emin olmadığında sorma: 25 dosyada sordu | Koordinat, `1982 Apr` / `930101` tarihleri, tarih adlı başlık satırı |

**Ders (22 Aralık'takinin aynısı, bir kez daha).** Kendi ürettiğimiz test kendi varsayımımızı taşır. Üretici her sütuna temiz bir rol veriyordu: "toplanan ölçü", "kimlik", "oran". Gerçek veride sütunların çoğu ölçümdür (sıcaklık, basınç, yaş, puan, fiyat) ve *hiçbiri* toplanmaz; program ise sayı gördüğünde önce toplamayı dener.

**Buradan çıkan tasarım sorusu.** Bugünkü mantık "toplanmayacağına dair kanıt yoksa topla". Gerçek veri tersini söylüyor olabilir: "toplanacağına dair kanıt yoksa sor ya da kayıt say". Toplanacağının kanıtı ne olabilir? Tutar ve adet gibi davranan sütunlar: çoğu satırda küçük, birkaç satırda çok büyük (sağa çarpık), sıfırın altına nadiren iner, satır sayısı arttıkça toplamı büyür. Ölçümler ise bir merkezin iki yanına dağılır. Bu kural yazılmadı; önce kullanıcıyla konuşulacak, çünkü soru sayısını artırır.

**Sence neden?** Uçuş numarası sütununu (1'den 8.500'e kadar tamsayılar, sık tekrar eden) program neden "adet" sandı ve hangi tek bilgi onu ele verirdi? (İpucu: aynı uçuş numarası her gün aynı kalkış ve varış noktasıyla tekrar ediyor; bir adet sütunu başka bir sütunu bu kadar iyi belirlemez.)

## Kanıt yoksa sayı yazma: güvenli açılış (26 Aralık 2026, tarayıcı sürümü)

**Soru.** Kullanıcı iki kötü seçeneği de istemedi: "yanlış veri sıkıntı, soru sormak sıkılıp kullanmama nedeni". Arkada bir kontrol olup olamayacağını sordu.

**Karar.** Üç katman:

1. **Kanıt.** Bir sayı ancak kanıtı varsa manşete yazılır. Kanıt: adı toplanan bir ölçü diyor (tutar, adet), bir çarpım ilişkisi var (tutar = adet × fiyat), plan çifti var, dosyadaki tek tutar benzeri sütun o, ya da tablo düz bir zaman serisi (her dönemde tek satır). Önceki mantık tersiydi: "toplanmayacağına dair kanıt yoksa topla".
2. **Kapı.** Ad kanıt verse de değer itiraz edebilir: birim başına hiç azalmayan sayı birikimlidir, enlem ve boylam koordinattır, bir kırılımı tek başına belirleyen tam sayı numaradır, hesap başına "önceki ± tutar" giden sayı bakiyedir. Bunlar toplanmaz.
3. **Güvenli açılış.** Kanıt yoksa program soru sorup ekranı kilitlemez. Özet kayıt sayısıyla açılır (her dosyada doğrudur), üstte en olası üç aday tek dokunuşluk düğme olarak durur. Seçim sütun adına göre hatırlanır.

**Sonuç (ayrıntı: `html/test/acik_veri/OKU.md`).** 98 gerçek dosyada emin ve yanlış 23'ten 2'ye indi; hiç görülmemiş 47 dosyada 12'den 3'e (iki düzeltmeden sonra 1). Bedeli: emin olmadığı dosya sayısı 25'ten 58'e çıktı.

**Denenip bırakılan.** Değerin dağılımı ("çoğu satırda küçük, birkaçında büyük") tek başına kanıt sayıldı; rüzgâr hamlesi, baryum oranı ve fırtına çapı da öyle dağılıyordu, üç yeni yanlış üretti. Şimdi dağılım yalnız adayların sırasını belirliyor. "Tabloda tek tam sayı sütunu varsa odur" kuralı da denendi; oda numarasını yeniden toplattı (`test/soru.js` yakaladı).

**Ölçümde dürüstlük.** Kurallar 98 dosyaya bakılarak yazıldı; o kümede iyi çıkması kanıt değildir. Bu yüzden ikinci bir küme toplandı ve kabul edilen cevapları program çalıştırılmadan önce yazıldı. Bir sonraki kural değişikliğinde yine yeni bir küme gerekir; bu ikisi artık "görülmüş" sayılır.

**Eklentiye taşıma (aynı gün).** Kanıt kuralı ve üç sınama `Otooz.vba`'ya taşındı (`OzNamedSum`, `OzShapeOk`, `OzIdLike`, `OzCumGroup`, `OzRoles` içindeki güven bloğu). Eklentinin seçenek satırı yok; emin değilse eskisi gibi metin kutusuyla sorar, yani "kanıt yoksa sayı yazma" ilkesi aynı, arayüz farklı. 23 gerçek dosyada iki ürünün kararı aynı çıktı. Okuma tarafındaki yenilikler (bitişik tarih, yıl sütunu, uzak tarih, tarih adlı başlık) ve iki sınama (belirleyen numara, hesap başına bakiye) eklentide yok; taşıma listesi `html/test/acik_veri/OKU.md`'de.

**Taşırken çıkan iki ders.** (1) "Tarihle hiç azalmıyor" sınaması, aynı ayda üç bölge yazan ve düzenli büyüyen bir satış tablosunu birikimli saydı (`abd_aylik.xlsx`, eklenti testi yakaladı); şimdi her tarihte tek satır şartı var. (2) "Dosya bu sütuna göre sıralıysa birikimli sayma" koruması, ülkeleri alt alta dizilmiş toplam vaka tablosunu da dışarıda bıraktı; şimdi birim değişirken değerin baştan başlayıp başlamadığına bakılıyor.

**Sence neden?** Program "Tutar" adlı sütunu görünce emin oluyor, "Sales" görünce de; ama "Arrivals" ya da "Öğrenci" görünce olmuyor. Listeye bu sözcükleri eklemek neden çözüm değil ve sütun hafızası bu boşluğu nasıl kapatıyor?

## Hazır eklenti dosyası: çift tıkla kurulum (25 Aralık 2026)

**Sorun.** Pakette `Kur.cmd` vardı ama yanında kuracağı dosya yoktu. İlk kullanıcı Alt+F11 ile makro düzenleyicisini açıp `Otopano.bas` dosyasını içe aktarmak ve `Otopano_Kur` çalıştırmak zorundaydı; `Otopano.xlam` ancak o zaman oluşuyordu. Bir yöneticiden ya da BT'den istenecek ilk adım buydu ve çoğu kişi orada bırakır.

**Neden öyleydi.** `.xlam` dosyasını Excel yazar; derleme sunucusunda (Linux) Excel yoktur. Bu yüzden "bir kere Excel'de üret, sonra dağıt" denmişti.

**Çözüm.** `.xlam` bir zip'tir. Makrolar içindeki `xl/vbaProject.bin` dosyasında durur. `excel/build_xlam.py` bu dosyayı kaynaktan kendisi yazar:

| Katman | Ne | Belirtim |
|---|---|---|
| Zip | Çalışma kitabı parçaları, şerit (`customUI/customUI.xml`), makro dosyası | OOXML |
| Bileşik dosya | `vbaProject.bin`: içinde klasör ve "akış" tutan küçük bir dosya sistemi (512 baytlık dilimler, dilim tablosu, ad sırasına göre ağaç) | MS-CFB |
| Makro projesi | `PROJECT` (modül listesi), `VBA/dir` (ad, kod sayfası, başvurular), `VBA/Otopano` (kod metni) | MS-OVBA |
| Sıkıştırma | Kod metni 4096 baytlık parçalarda "şu kadar geriden şu kadar bayt kopyala" belirteçleriyle sıkışır | MS-OVBA 2.4.1 |

Derlenmiş kod yazılmaz. Excel normalde kaynağın yanına derlenmiş hâlini (p-code) de koyar; `_VBA_PROJECT` akışına sürüm olarak `0xFFFF` yazınca Excel "bu benim sürümümle derlenmemiş" der ve açılışta kaynaktan kendisi derler. İmzasız makro üreten her araç (ör. XlsxWriter'ın `vbaProject.bin` eklemesi tersini yapar: hazır dosyayı taşır) bu ikisinden birini seçer; biz kaynağı seçtik çünkü derlenmiş biçim belgelenmemiştir.

Şerit tanımı VBA'daki `RibbonXml()` işlevinden gelir; o işlev derleme sırasında LibreOffice'te çalıştırılır (`excel/test/ar/serit_xml.py`) ve çıktısı dosyaya konur. `Otopano_Kur` da aynı işlevin çıktısını koyuyordu; iki yol aynı şeridi verir.

**Nasıl doğrulanıyor.** Dosya üç bağımsız okuyucuyla geri okunur ve modül metni `Otopano.bas` ile bayt bayt karşılaştırılır: `olefile` + `oletools` (`excel/test/xlam_kontrol.py`), LibreOffice (`excel/test/xlam_ac.py`). Şeritteki her düğmenin çağırdığı yordamın kodda bulunduğu da denetlenir. İki kez üretilen dosya aynıdır (içine tarih yazılmaz), böylece SHA256 karşılaştırılabilir.

**Doğrulanmayan.** Gerçek Excel'in dosyayı açıp açmadığı. Okuyucuların üçü de Excel'den hoşgörülüdür; Excel dilim tablosunda ya da `dir` akışında küçük bir uyumsuzlukta "okunamayan içerik" der ve makroyu atar. Bu yüzden: (1) eski yol pakette durur (OKU-BENI, B adımı), (2) 1.3.0 paketi gerçek Excel'de `Kur.cmd` denenmeden yayımlanmaz.

**Alternatifler ve neden seçilmedi.**
- *Windows'lu CI'da Excel çalıştırmak:* GitHub'ın Windows makinesinde Office yok; lisanslı kendi makinemiz gerekir.
- *Dosyayı bir kere elle üretip depoya koymak:* her sürümde elle iş, unutulur; içindeki kodun depodaki kaynakla aynı olduğu kanıtlanamaz.
- *Office eklentisi (web tabanlı, mağazadan):* makro gerekmez ama sunucu, kimlik ve mağaza onayı ister; "tek dosya, internet yok" sözünü bozar.
- *İmzalamak:* kod imzalama sertifikası yıllık ücretlidir; kurum kendi sertifikasıyla imzalayabilir (KURULUM.md).

**Sence neden?** Paketteki dosyanın içindeki kodun `Otopano.bas` ile aynı olduğunu her sürümde otomatik denetliyoruz. Kod zaten aynı kaynaktan üretiliyorsa bu denetim neyi yakalar? (İpucu: sıkıştırıcıdaki bir hata derlemeyi bozmaz, kodu sessizce bozar.)

## "Şunu değiştirmek istersem"

| İstek | Dokunulacak yer, sırasıyla |
| --- | --- |
| Yeni rapor biçimi | `html/src/tidy.js` + `excel/src/Otoduz.vba` → örnek dosya `html/test/rapor*/` → beklenen sayı programdan bağımsız |
| Yeni denetim | `denetim.js` + `Otodenet.vba` → rastgele doğru raporda 0 yanlış alarm |
| Sayı yazımı | `data.js › fmtCompact`, özet için `ozet.js › ozHane`; inen Excel `ozxl.js` |
| Yeni formül | `fx.js › FX` ya da `fx2.js`; tarih döndürüyorsa `numFmt` ver |
| Her değişiklikten sonra | `cd html && python3 build.py`, `cd excel && python3 build_vba.py`; CI derlenen dosya eskiyse durur |

## Sorun giderme

| Belirti | Olası neden | Ne yap |
| --- | --- | --- |
| Özet "liste" diyor, eğilim yok | Tarih sütunu metin ya da iki tarih var | "Program bu veriyi şöyle okudu" satırında Düzelt |
| "2 toplam tutmuyor" ama rapor doğru | Süzülmüş ALTTOPLAM | Bilinen sınır; süzgeci kaldırıp yeniden aç |
| Toplam eksik | Hücrede #YOK, #BAŞV! | Özetin üstünde hangi satır olduğu yazar |
| DÜŞEYARA #YOK | Boşluk ya da harf farkı | Veriyi düzelt › Eşleşme kontrolü |
| Eklenti yavaş | 50 bin satır | Tarayıcı sürümünü kullan |

## Burada bir test daha yapalım
Eklentinin yeni tarih biçimi LibreOffice'te sınandı; gerçek Excel'de DÜŞEYARA ve ÇAPRAZARA ile bir kez elle denenmeli.
Tek grafik eklerken art arda gelen üç soru (tooltip, drillthrough, yer imi) ve aylık veride listenin "Günlük", "Haftalık" ile başlaması karar bekliyor.

## Mülakat soruları
- **Bütün testler yeşilken program nasıl yanlış sayı verebiliyordu?** Testler programın beklediği düzgün listelerle yazılmıştı. Birleşik hücreli raporda iki vardiya sessizce gruptan düştü. Sonra beklenen sayıyı programdan bağımsız hesaplayan ve gerçek rapor biçimlerini deneyen testler eklendi.
- **Neden yüzdeye göre değil tutara göre sıralıyorsun?** Yüzde küçük tabanda büyür: 1.000'den 11.000'e çıkan grup, 14 binden 111 bine çıkanın önüne geçiyordu.
- **İki ürünün aynı kaldığını nasıl biliyorsun?** Aynı dosyalar, aynı bağımsız doğru cevaplar; ayrıca uzun ve yan yana biçimin aynı özeti verdiği rastgele tablolarla denenir (`hoyrat.js`).

## Ortak içe aktarma paketi (22 Aralık 2026)
CSV ve yapıştırma okuması `html/src/ice-aktarma.js`'e geçti (kaynağı `ysfdurak.com/sablonlar/ice-aktarma`; kopya elle değişmez). Düzelen: ilk hücresinde tırnak ya da `12"` geçen dosya tek sütun sanılıyordu; metin olmayan dosya sessizce boş görünüyordu. Test: `html/test/ice_aktarma.js`. Excel eklentisinin (VBA) kendi okuyucusu yok, dosyayı Excel açar.

## Zor sorular ve kendini test et

Cevaplar örnektir; söylemeden önce kendi deneyimine göre düzelt.

- **"Copilot varken neden bu?"** Copilot düzgün tablo ister ve dosyayı buluta alır. Bu araç raporu olduğu gibi okur, dosya bilgisayarda kalır, sayının satırlarını gösterir.
- **"Kodu yapay zekâ yazdıysa sen ne yaptın?"** Hangi raporun gerçek hayatta nasıl göründüğünü ve hangi sonucun yöneticiyi yanıltacağını ben söyledim. Çıkan özeti elimdeki sayılarla karşılaştırdım.
- **"Yanlış alarm verirse?"** Emin değilse susar. Gerçek dosyalarla denenince önceki sürümün 256 uyarısının hepsinin yanlış olduğu görüldü; şimdi 5 dosyada 8 uyarı var, hepsi doğru.

<details><summary>Excel hücresinde 45.823 görüyorsun. Veri bozuk mu?</summary>
Hayır, biçim eksik. Aynı sayı tarih biçimiyle bir güne döner.
</details>
<details><summary>Toplam sütunu neden özetten çıkarılıyor?</summary>
Zaten satırların toplamıdır; sayılırsa sonuç iki katına çıkar.
</details>
<details><summary>Kuralı yalnız JavaScript'te değiştirdin. Ne olur?</summary>
Tarayıcı ile eklenti farklı sonuç verir. Aynı dosyalar iki tarafta denendiği için test kırmızı olur.
</details>

**5 dakikalık anlatım:** "Toplamı yanlış rapor" örneğini aç → kırmızı kutuda hangi satırın toplama girmediğini oku → özet kartına tıkla, satırları göster → Excel'e aktar.

## Kavram sözlüğü

| Terim | Anlamı |
| --- | --- |
| Rol | Sütunun ne işe yaradığı: tarih, ölçü, plan, kırılım |
| Kırılım | Toplamın bölündüğü başlık (bölge, ürün) |
| Durum listesi | Bir günün fotoğrafı (stok sayımı); günler toplanmaz |
| Ara toplam | Raporun içine yazılmış, tekrar sayılmaması gereken satır |
| VBA | Excel'in içindeki makro dili |
| Küp arşivi | Şirket küpünden çekilen verinin yıllarca saklanan kopyası |
