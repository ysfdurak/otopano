# Kullanıcı gözüyle: sadeleştirme (3 Aralık 2026)

## Teşhis

Program özelliklere göre dizilmişti, kullanıcının sorusuna göre değil. Her şey aynı anda ekrandaydı; "burada ne yapabilirim?" sorusunun cevabı görünmüyordu.

Bu sorunu teknik testler bulmadı, çünkü hepsi geçiyordu. Bulan, kullanıcının kendi cümlesi oldu: "fazla kalabalık, nerede ne yapabileceğin belli değil". **Ders:** Ekran ve menü eklendikçe her seferinde görevle gezmek gerekir ("bir tekrarı bul", "DÜŞEYARA yaz").

## Önce / sonra (örnek veri, 1350 px)

| | Önce | Sonra |
| --- | --- | --- |
| Üst sekme | Pano · Özet · Analiz · Excel araçları (+5 alt sekme) | Pano · Özet · **Veriyi düzelt** · **Formül ve araçlar** · Küp arşivi |
| Bir araca inmek | 3 kat (Excel araçları → Araçlar → araç) | 2 kat, ya da tek adımda **"Ne yapmak istiyorsun?"** araması |
| Pano üst düğme sırası | 2 sıra: süzgeçler + 4 ayrı düğme (Grafikler, Hazır düzenler, Yer imleri, Etkileşimler) | 1 sıra: süzgeçler + tek **Pano ayarları** menüsü |
| Sol ray | Veri kontrolü kutuları, bulgular ve 8 sütunun tip/hesap seçimi hep açık | Tek satır durum ("2 bulgu, 2 düzeltme açık") + **Gör ve düzelt**; sütunlar kapalı başlık altında |
| "Analiz" | Genel ad, içi yalnız enflasyon/bütçe hesabı | **Enflasyon ve bütçe** adıyla Formül ve araçlar altında |
| Excel şeridi | 9 grup, 44 üst öğe, 287 komut | 6 grup, 24 üst öğe, 236 komut. Excel'in kendi yaptığı 51 iş menüden çıktı (aşağıda) |

## Yeni yerleşim

```
Pano                → süzgeçler · Pano ayarları ▾ (grafik seç, hazır düzen, yer imleri, etkileşimler)
Özet                → değişmedi
Veriyi düzelt       → Veri kontrolü | Eşleşme kontrolü | Karşılaştır ve profil (benzersiz, yinelenen, iki liste, veri profili)
Formül ve araçlar   → Formüller | Araçlar (+ Diğer araçlar: QR/barkod, renge göre say) | Senaryolar | Enflasyon ve bütçe
Küp arşivi          → değişmedi
Her alt bölümde     → "Ne yapmak istiyorsun?" araması (formül, araç ve bölüm adlarında)
```

Excel şeridi aynı başlıklara indi:

- **Özet:** Ne yapmak istiyorsun? (ilk sırada) · Otomatik tasarla · Şablondan kur · PDF · Satırları göster · Dil
- **Pano:** Dosyalardan pano kur · Tüm grafikler · Yazarak grafik iste · menüler: Pano kur, Grafik ekle, KPI ve harita, Şablon ve rapor, Etkileşimler
- **Veriyi düzelt:** Eşleşme kontrolü · menüler: Temizle ve karşılaştır, Ayıkla ve maskele
- **Formül ve araçlar:** menüler: Formül yaz (Arama, Mantık, Sayı ve istatistik, Metin, Tarih, Finans alt menüleri), Birleştir ve özetle, Denetim, Sırayla ekle ve senaryo · Enflasyon ve bütçe düğmesi
- **Küp ve arşiv:** filtre paneli, uygula ve güncelle, yılı arşivle, rapor, analiz, klasör, demo
- **Diğer araçlar:** az kullanılan pratik komutlar

## Kararlar ve nedenleri

- **İlk turda hiçbir özellik silinmedi, yalnız yerleri değişti.** İç bölüm adları (`fx`, `match`, `tools`...) korundu. Böylece senaryolar, eski bağlantılar ve testler kırılmadı.
- **Gruplar kod adıyla değil soruyla adlandırıldı.** "Metin: ek" ya da "Sayı: ek" gibi gruplar, kodun nereye eklendiğini anlatıyordu; kullanıcıya bir şey söylemiyordu.
- **Az kullanılan araçlar gizlenmedi.** "Diğer araçlar"da duruyorlar ve aramayla da bulunuyorlar (kullanıcının seçimi).
- **Şeritteki grup adı karşılaştırması dile dayanıklı.** Derleme bazı grup adlarını İngilizceye çeviriyor, bazılarını çevirmiyor. Şerit iki adı da aynı dile getirip karşılaştırıyor (`RibEq`). Bu yapılmazsa İngilizce Excel'de gruplar yanlış menüye düşüyor.
- **Şerit yalnız kurulumda yazılır.** `Otopano_Kur` yeni şeridi eklenti dosyasının içine koyar. Kod sonradan mevcut eklentiye içe aktarılırsa şerit eski kalır. Güncellerken boş kitapta `Otopano.bas` içe aktarılıp `Otopano_Kur` çalıştırılmalı (OKU-BENI, adım A).

## İkinci tur: Excel'in zaten yaptığı işi tekrar vermemek

Kullanıcının ilkesi: "Excel'de normalde yapabildiği bir işi tekrar vermenin anlamı yok." Ürünün sözü de bununla netleşti:

> **Excel raporunu birkaç dakikada, sayılarının nereden geldiği belli olan tek sayfalık bir yönetici özetine çevirir; veri bilgisayarından çıkmaz.**

Diğer her şey bu sözü destekleyen yardımcıdır: veriyi düzeltmek, eşleşmeyeni bulmak, küp arşivi.

**Menüden çıkan 51 iş.** Kod duruyor; eski senaryolar ve kaydedilmiş adımlar çalışmaya devam eder.

| Excel'deki karşılığı | Çıkan komutlar |
| --- | --- |
| Giriş → Bul ve Seç → Özel Git | Formüllü / sabit / boş / görünür hücreleri seç |
| Koşullu biçimlendirme | Yinelenenleri / benzersizleri vurgula |
| Veri → Yinelenenleri kaldır, `BENZERSİZ` | Benzersiz liste çıkar |
| Tablo olarak biçimlendir, Otomatik sığdır | Satırları sırayla renklendir, Hızlı tablo biçimlendir, Otomatik sığdır |
| Formüller → Öncülleri / ardılları izle, Formülleri göster, Hata denetimi | İzleme okları, formülleri göster, döngüsel başvuru |
| Veri → Bağlantıları düzenle | Dış bağlantıları listele / kır |
| Dosya → Dışa aktar → PDF | Sayfayı PDF yap |
| Değer olarak yapıştır | Formülleri değere çevir |
| Veri doğrulama, Ekle → Onay kutusu, Gizli sayfaları göster, hücre biçimi | Açılır liste, onay kutusu, gizli sayfaları aç, madde işareti |
| Ekle → Grafik (Excel'in hazır türleri) | Çizgi, çubuk, sütun, pasta, halka, alan, dağılım, yığılmış türler, ağaç haritası, güneş patlaması, huni, şelale, histogram, kutu, kabarcık, radar, pareto, birleşik |

Tek işlevli formüller (TOPLA, YIL, SOLDAN...) bir önceki sürümde zaten gizlenmişti. Bunlar Excel'de aynı adla yazılıyor; ararken eş anlamlısıyla yazınca yine bulunuyor.

**Kalanlar ve neden kaldıkları:**

- **Excel'de hiç yok:** otomatik pano ve özet, "bu sayı nereden geldi", eşleşmeme nedeni ve düzeltme, Türkçe karakter onarma, farklı yazımları birleştirme, küp arşivi, çevrimdışı il haritaları, KPI kartları, Gantt, kontrol grafiği, bullet grafiği.
- **Excel'de çok adım ister:** birleştirilmiş hücreleri çözüp aşağı doldurma, boş satır ve sütun silme, değere göre sayfalara bölme, pivotu açma, sayfaları alt alta birleştirme, seçili formülleri toplu EĞERHATA ile sarma, renge göre sayma.

**Tarayıcı sürümünde farklı olan:** Tarayıcıda Excel olmadığı için benzersiz liste, yinelenenler ve temel grafik türleri orada kalıyor. Formüllerin aramadaki listesi iki tarafta aynı (gizli tek işlevliler aramada çıkmıyor).

## Testler

- `html/test/sade.js` 26 denetim yapar:
  - 5 üst sekme ve alt bölümler (TR/EN),
  - arama sonuçlarının doğru yere götürmesi (yinelenen → Karşılaştır, düşeyara → Formüller, enflasyon → Enflasyon ve bütçe),
  - Pano ayarları menüsü ve iç menülerin açık kalması,
  - 390 px'te taşma olmaması, konsol hatası olmaması.
- `excel/test/ar/serit_kontrol.py`: şerit XML'i TR ve EN'de üretilir. Komut sayısı ve kimlikleri iki dilde aynı olmalı. İlk turda eski şeritle karşılaştırıldı (287 = 287, fark yok). İkinci turda 51 komut bilinçli olarak gizlendi; kalan 236 komutun hepsi şeritte (`runkat`: eksik yok).

## Sıradaki adımlar / burada bir test daha yapalım

- **Görevle gezme (5 dakika, sen):** Gerçek bir stok raporu aç, şu üç işi yardım metni okumadan dene:
  1. "Bu raporda tekrar eden ürün var mı?"
  2. "Fiyatı başka listeden getir"
  3. "Yöneticiye tek sayfa özet gönder"

  Takıldığın yeri yaz.
- **Özet sayfası** hâlâ uzun (telefonda yaklaşık 4.100 px). Ayrıntı tablolarının kapalı gelmesi düşünülebilir.
- **Enflasyon ve bütçe** ilk ekranında 15 açılır kutu var. "Kaynaklar ve ayarlar" başlığının ilk açılıştan sonra kapalı gelmesi daha iyi olur.

## Gerçek Excel denemesi (7 Aralık 2026): dört bulgu

Kullanıcı eklentiyi kendi Excel'inde denedi. Teknik testlerin hiçbiri bu dört sorunu yakalamamıştı. Hepsi düzeltildi; tarayıcı sürümünün karşılığı da aşağıda.

| # | Bulgu | Neden oluyordu | Düzeltme | Tarayıcıda |
| --- | --- | --- | --- | --- |
| 1 | "İç Anadolu", "Ic Anadolu", "iç anadolu" ve sonda boşluklu yazım ayrı bölge sayılıyordu | Eklenti formülleri (ETOPLA) Excel'deki ham hücrelere bakıyor; tarayıcının "Farklı yazımları birleştir" adımı eklentide yoktu | Özet kurulmadan önceki onay penceresi "N hücrede aynı değer farklı yazılmış; özet kurulurken birleştirilir" diyor. Evet denince hücrelere doğru yazım yazılıyor. Kural tarayıcıyla aynı: harf büyüklüğü, Türkçe karakter, baş/son boşluk ve noktalama farkı aynı değer; doğru yazım önce düzgün büyük/küçük harfli, sonra Türkçe karakterli, sonra en sık olan. Özetin 2. satırına tarayıcıdakiyle birebir aynı not yazılıyor ("Bölge: 1 değerin farklı yazımları birleşti. Örnek: Ic Anadolu, iç anadolu → İç Anadolu") | Zaten okurken birleştiriyordu; test eklendi |
| 2 | TR/EN düğmesi yalnız Özet grubunu çeviriyordu | Şerit etiketlerinin Türkçe sözlüğü, şerit İngilizce açıkken kurulursa İngilizce doluyordu (derleme bölüm adlarını LX ile sarıyor). Türkçe'ye dönünce yalnız sarılmamış Özet düğmeleri dönüyordu | Sözlük her zaman Türkçe kuruluyor, çeviri yalnız etiket istenirken yapılıyor | Dil düğmesi zaten bütün ekranı çeviriyor (`sade.js`, `first.js`) |
| 3 | Korumalı özet sayfasında "Otomatik tasarla" İngilizce Excel hatası veriyordu | Özet, etkin sayfadan kurulur; etkin sayfa özetin kendisiydi | Özet sayfasında basılırsa: "Bu sayfa Otopano'nun yönetici özeti; korumalı ve veri içermiyor. '<veri sayfası>' sayfasına geçip özeti yeniden kurayım mı?" Evet denince geçip kuruyor. Ham hata iletisi de genel olarak Türkçe açıklamaya çevrildi (korumalı sayfa ise ne yapılacağı söyleniyor) | Tarayıcıda korumalı sayfa yok |
| 4 | "Tüm grafikler" ~45 sn donuyordu, ilerleme yoktu | Binlerce satırlık listeye formül yazılırken Excel her adımda yeniden hesaplıyordu; ilerleme gösterilmiyordu | Liste kurulurken hesaplama sona bırakılıyor; durum çubuğu 4 adımı ve "3.000 / 12.000 grafik yazıldı" sayacını gösteriyor; "Panoda" sütunu bütün sütun yerine ilk 5.000 satıra bakıyor | Aynı liste tarayıcıda 43 ms'de açılıyor |

**Testler:**
- `serit_kontrol.py`: İngilizce açıkken kurulan şeritte bölüm etiketi sözlüğü Türkçe kalmalı ve Türkçe'ye dönünce "Pano" olmalı. Bu test düzeltmeden önce kırmızıydı.
- `runoz.py 10_yildiz.xlsx`: 4 bölge (birleşmiş), not satırı, yılbaşından beri +%10,6; korumalı özet sayfasında "Otomatik tasarla" sorulup veri sayfasından yeniden kuruluyor; Türkçe hata metni.
- `html/test/oz/aykiri.js`: tarayıcıda bölge yazımlarının birleşip aynı notla bildirildiği.

**Ders:** Bu dört bulgunun dördü de teknik testte değil, gerçek kullanımda çıktı. Özellikle 2 ve 4, ancak gerçek Excel'de ve gerçek boyutta veriyle görülebiliyor. **Burada bir test daha yapalım:** "Tüm grafikler"i aynı büyük dosyada yeniden ölçüp yeni süreyi buraya yazalım.
