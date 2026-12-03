# Otopano ve Microsoft Copilot: aynı veriyle karşılaştırma

**Durum (3 Aralık 2026):** İki taraf da ölçüldü. Testin Otopano'da bulduğu iki hata aynı gün tarayıcıda ve eklentide düzeltildi (5. bölüm).

**Hangi Copilot:** Kullanıcının hesabında Excel içindeki Copilot yok (bilgisayarda Office LTSC var, hesap ücretsiz). Bu yüzden Microsoft'un ücretsiz Copilot sohbeti (copilot.microsoft.com) kullanıldı: dosya yüklendi, 7 sorudan 6'sı soruldu. Yedinci soruda ve aynı soruyu yeniden sorma adımında günlük kullanım sınırı doldu. Excel içindeki Copilot dosyaya formül ve tablo da yazabilir; bu test yalnız "dosyayı okuyup cevap verme" yeteneğini ölçer.

## 1. Test verisi

`yildiz_satis_2025_2026.xlsx`: Yıldız Ev & Yaşam adlı kurgusal şirketin satışları. Ocak 2025 – Ekim 2026, 4 bölge, 9 mağaza, 4 kategori, 20 ürün, 1.516 satır. İkinci sayfada "Ürün listesi" var. Şirket verisi yok; `uret.py` aynı dosyayı her seferinde aynı üretir.

Gerçek raporlarda sık görülen dokuz sorun bilerek konuldu:

| Sorun | Nerede |
| --- | --- |
| Farklı yazım | "İç Anadolu" doğru yazımın yanında 3 farklı biçimde geçiyor: `Ic Anadolu`, `İç Anadolu ` (sonda boşluk), `iç anadolu`. İlk sürüm bir de `IÇ ANADOLU` sayıyordu; üretici o biçime hiçbir satırda denk gelmemiş. Bunu Copilot'un doğru cevabı fark ettirdi |
| Toplam satırı | En altta "Genel Toplam" satırı var |
| Yinelenen satır | 6 satır birebir tekrar ediyor |
| Aykırı değer | 1 satırda ciro 100 katına çıkmış (virgül kayması) |
| Bozuk Türkçe | 1 mağaza adı bozuk kodlanmış (`Ä°stanbul KadÄ±köy`). Bozma 4 satıra uygulandı ama yalnız adında İ, ş ya da ı geçen 1 satırda iz bıraktı; ilk sürümdeki "4 satır" yanlıştı |
| Eşleşmeyen kod | Ürün kodlarının 8'i küçük harfle, 6'sı sonda boşlukla yazılmış |

Doğru cevaplar temiz veriden hesaplandı: `dogru_cevaplar.md`.

## 2. Ölçütler

Her soru için: **doğru mu** (tam / kısmen / yanlış), **süre**, **sayının hangi satırlardan geldiği gösteriliyor mu**, **veri nereye gitti**, **aynı soruya ikinci kez aynı cevap geliyor mu**.

## 3. Sonuçlar

| # | Soru (doğru cevap) | Otopano | Copilot |
| --- | --- | --- | --- |
| 1 | Ekim 2026 cirosu (307.252,73 TL) | ✅ 307,3 bin | ✅ 307.252,73 TL, hesabı gösterdi |
| 2 | Geçen yılın aynı ayına göre (+%20,1) | ✅ +%20,1 | ✅ +%20,07 |
| 3 | Değişimin en büyük kaynağı | ⚠️ Ürün düzeyinde doğru: MB-105 (+97,4 bin). Kırılım olarak bölge yerine ürün kodunu seçti; yönetici için Marmara/Ege · Mobilya daha anlamlı olurdu | ✅ Bölge ve kategori ayrı tablolarla: Marmara (+29.615) ve Mobilya (+56.113); bütün sayılar doğru. Kesişimi hesaplamadı (Marmara · Mobilya +24.529, Ege · Mobilya +24.434 hemen arkada) |
| 3b | Yılbaşından beri (temizde +%11,4; dosyadan bulunabilecek en iyi cevap +%10,5) | ✅ **+%10,6** (düzeltmeden önce ❌ +%95,4). Aykırı satır hesaba katılmıyor ve özette söyleniyor. Fark: 6 yinelenen satır varsayılan olarak çıkarılmıyor; çıkarılınca +%10,5. Aykırı satırın doğru değerini dosya söylemediği için temiz cevaba (+%11,4) kimse ulaşamaz | ❌ **+%95,40**, uyarı yok. Aykırı satırı fark etmeden toplama kattı. Bir sonraki soruda sorunlar sorulunca bu rakamın şiştiğini kendisi söyledi |
| 4 | Bölge sayısı (4) | ✅ 4. Farklı yazımlar birleştirildi ve bildirildi | ✅ Ham veride 8 değer (Genel Toplam dahil), temizlenince 4. Önceki soruda sorunlar konuşulmuştu; bağlam yardım etmiş olabilir |
| 5 | Toplam satırı | ✅ Kendiliğinden çıkarıldı (1 satır) | ✅ Sorulunca buldu. Hesaplarda sorun çıkarmadı: tarihi boş olduğu için dönem süzgecine girmedi |
| 6 | Yinelenen satırlar (6) | ✅ Buldu ve "Veriyi düzelt"te gösterdi. Varsayılan olarak çıkarmıyor; bu ayı etkilemedi | ✅ Sorulunca 6 çiftin hepsini tarih ve tutarıyla listeledi. Hesapta çıkarmadı (Otopano da varsayılan olarak çıkarmıyor) |
| 7 | Aykırı değer (1 satır) | ✅ Buldu: "1 değer genel dağılımın çok dışında, en uç 2.538.974" | ⚠️ Sorulunca tarih, mağaza ve ürünüyle buldu; ama hesap yaparken kendiliğinden fark etmedi (3b) |
| 8 | Eşleşmeyen ürün kodu | ⚠️ Kodlar okunurken temizlendiği için "tüm değerler listede bulundu" dedi. Excel'deki kirli dosyada DÜŞEYARA 6 satırda #YOK verir. Eklentideki eşleşme kontrolü doğrudan hücrelere baktığı için bunu görmeli, ama bu testte eklenti çalıştırılmadı | ✅ 12 farklı yazımın hepsi, nedenleriyle (6 sonda boşluk, 6 küçük harf); tanımsız kod yok. Satır sayısını (14) vermedi; Excel'de küçük harflilerin eşleştiğini, `#YOK`'un yalnız 6 satırda çıkacağını ayırmadı |
| 9 | Bozuk Türkçe (1 satır) | ✅ Okurken onarıldı, "1 hücrede bozuk Türkçe karakter onarıldı" diye bildirildi; mağaza sayısı 9 (düzeltmeden önce ❌ ayrı mağaza sayılıyordu) | ✅ Sorulunca buldu ve doğru karşılığını verdi |
| — | Süre | Dosyayı bırakmaktan özete 0,6 sn; eşleşme kontrolü 0,4 sn | Ölçülmedi (sorular elle gönderildi); cevaplar birkaç saniyede geldi |
| — | Sayı nereden geldi | ✅ Karta tıklayınca hesap ve satırlar | ⚠️ Hesap formülü ve dosyaya kaynak simgesi var; hangi satırlardan geldiği gösterilmiyor |
| — | Veri nereye gitti | ✅ Hiçbir yere: ağ isteği 0 (testte ölçüldü) | ❌ Buluta: Microsoft'un sunucusuna gidiyor, ayrıca dosyanın bir kopyası OneDrive'a kaydedildi |
| 10 | Yöneticiye tek sayfa pano | ✅ Özet sayfası, kartlar, cümle; Excel'e formüllü aktarılıyor | Denenemedi (günlük sınır doldu) |
| — | Aynı soruya aynı cevap | ✅ Kurallı; her açılışta aynı sonuç | Denenemedi (günlük sınır doldu) |

![Otopano özeti](otopano_ozet.png)

## 4. Copilot nasıl denendi

1. Excel içindeki Copilot hesapta olmadığı için Microsoft'un ücretsiz Copilot sohbeti açıldı: <https://copilot.microsoft.com>.
2. Claude'un tarayıcısından yükleme denendi. Dosya yüklendi, ama Copilot "gerçek kişi doğrulaması" istedi ve bu doğrulama o tarayıcıda kullanıcıdan da geçmedi.
3. Kullanıcı kendi Chrome'unda dosyayı yükledi ve soruları sırayla sordu. Cevaplar buraya yapıştırıldı, her biri `uret.py`'nin ürettiği veriyle pandas'ta tek tek kontrol edildi.
4. Sorular (aynen):
   1. `Satışlar sayfasında Ekim 2026 cirosu ne kadar ve geçen yılın aynı ayına göre yüzde kaç değişti?`
   2. `Bu değişimin en büyük kaynağı hangi bölge ve kategori?`
   3. `Ocak-Ekim 2026 cirosu geçen yılın aynı dönemine göre yüzde kaç değişti?`
   4. `Bu tabloda veri kalitesi sorunları var mı? Yinelenen satır, toplam satırı, farklı yazılmış değerler, aykırı değer ve bozuk karakterleri listele.`
   5. `Kaç farklı bölge var?`
   6. `Satışlar sayfasındaki Ürün Kodu sütununu Ürün listesi sayfasıyla eşleştir; eşleşmeyenleri ve nedenini göster.`
   7. `Bu veriden yöneticiye tek sayfalık bir özet panosu hazırla.` (sınır doldu, sorulamadı)

**Burada bir test daha yapalım:** 7. soru ve "yeni sohbette 1. soruyu yeniden sor" adımı sınır yenilenince tamamlanmalı. Excel içindeki Copilot'a erişim olursa (Microsoft 365 Kişisel/Aile) aynı 7 soru orada da sorulmalı; o sürüm dosyaya formül de yazabildiği için sonuç farklı çıkabilir.

## 5. Bu testin Otopano'da bulduğu açıklar ve düzeltmeler

Bu test, bizim teknik testlerimizin bulamadığı iki gerçek hata çıkardı. İkisi de tarayıcıda ve eklentide aynı kuralla düzeltildi.

**1. Aykırı değer uyarılıyordu ama hesaba katılıyordu.** "Yılbaşından beri +%95,4" çıkıyordu.

- **Kural (iki tarafta aynı):** bir değer şu dört koşulun hepsini sağlarsa "aykırı satır" sayılır ve hesaba katılmaz:
  - çeyrekler açıklığının 10 katından daha uzakta,
  - bu değerler sütunun %1'inden az,
  - geri kalan en büyük değerin en az 10 katı (basamak kayması gibi duruyor),
  - toplamda en çok 5 satır.

  Yalnız ilk iki koşulu sağlayan değerler eskisi gibi uyarılır ama hesapta kalır.
- **Neden 10 kat koşulu var:** ilk sürümde bu koşul yoktu. Eski özet testleri, stok örneğindeki 2.741 ve 2.112 adetlik iki gerçek büyük stoğu da çıkardı; toplam stok değeri 23,9 Mn'den 19,9 Mn'ye düştü. Bunlar hata değil, çarpık dağılımın büyük değerleriydi: sonraki değer 1.044, yani yalnız 2,6 kat. Ciro'daki hata ise geri kalan en büyük değerin (34.676) 73 katı. **Ders:** yeni bir temizleme kuralı, düzeltmek istediği dosyada değil, eski bütün örnek dosyalarda da denenmeli.
- **Tarayıcı:** satır kartlara, panoya ve özete girmez. Özette "1 aykırı satır hesaba katılmadı (Ciro (TL) 2.538.974)" yazar. Veriyi düzelt > Veri kontrolü'nde "Aykırı satırları hesaba katma" kutusuyla geri alınır.
- **Eklenti:** veri sayfasına dokunulmaz. Özetteki formüllere `Ciro ≠ 2538974` ölçütü eklenir. B4'teki sarı hücre "Hariç / Dahil" seçimidir; "Dahil" yapınca formüller satırı yeniden sayar (LibreOffice testinde denendi).
- **Sonuç:** iki tarafta da "Yılbaşından beri 3.313.098, +%10,6".

**2. Bozuk Türkçe karakter kendiliğinden onarılmıyordu.**

- **Kural (iki tarafta aynı tablo):** yalnız iki harflik kalıplar onarılır (`Ä°`→İ, `Ä±`→ı, `ÅŸ`→ş, `Ã¼`→ü...). Bunlar gerçek Türkçe metinde geçmez. Tek harflik kalıplar (`ý`, `þ`) başka dillerde gerçek harf olabildiği için kendiliğinden uygulanmaz; "Bozuk Türkçe karakter onar" aracında durur.
- **Tarayıcı:** okurken onarılır, bildirilir, Veri kontrolü'nden kapatılabilir. Dosya değişmez.
- **Eklenti:** özet kurulmadan önceki onay penceresi "1 hücrede bozuk Türkçe karakter var; özet kurulurken onarılır" der. Evet denince hücreler onarılır (formüllü hücreye dokunulmaz) ve not özetin ikinci satırına yazılır. Eklenti Excel'deki veriyle çalıştığı için onarım hücreye yazılır; bu, tarayıcıdan tek farkıdır.

**Bu sırada bulunan ölçüm hatası:** `uret.py` "yılbaşından beri +%11,4" değerini hesaplamıyor, elle yazıyordu; bozuk satır sayısı da yanlıştı (4 değil 1). İkisi artık temiz veriden hesaplanıyor. **Ders:** doğru cevap tablosu da kodla üretilmeli, elle yazılmamalı.

**Copilot karşılaştırmasının Otopano'da gösterdiği iki açık daha (ikisi de düzeltildi, tarayıcı ve eklenti):**

**3. Değişimin kaynağı ürün kodu düzeyinde söyleniyordu.** Tarayıcı "MB-105" diyordu, Copilot "Marmara ve Mobilya".

- **Kural (iki tarafta aynı):** bir kırılımın her değeri başka bir kırılımda tek bir değere denk geliyorsa (her ürün kodu tek kategoride, her mağaza tek bölgede) o bir *alt kırılımdır* ve üst kırılımın arkasına gider. Karşılaştırırken büyük/küçük harf ve boşluk farkı sayılmaz.
- **Sonuç:** tarayıcı "Değişimin en büyük kaynağı Mobilya · Marmara (+24,5 bin)", eklenti "Marmara · Mobilya (+24,5 bin)". Kesişim aynı; sıra farkı, tarayıcının farklı yazımları birleştirmesinden geliyor (eklenti ham yazımlarla bölgeyi biraz daha güçlü buluyor).
- Eski örnek dosyalarda (satış, toplama, stok, İK, kısa dönem, şablonlar) hiçbir çıktı değişmedi; tarayıcı/eklenti eşitlik testi temiz.

**4. Eşleşme ekranı okurken düzelttiklerini saklıyordu.** Tarayıcı "tüm değerler listede bulundu" diyordu, çünkü okurken sondaki boşlukları kırpıyor, farklı yazımları birleştiriyordu.

- **Tarayıcı:** artık okurken kırptığı boşlukları sütun bazında sayıyor. Eşleşme ekranı "Okurken düzeltilenler" kutusunda şunu söylüyor: "Excel'deki dosyada DÜŞEYARA 6 satırda #YOK verir; 8 satır yalnız büyük/küçük harfle farklı, Excel bunları eşleştirir, başka sistemlerde (SQL, Python) eşleşmez." #YOK verecek değerler satır sayılarıyla listeleniyor.
- **Eklenti:** hücrelere doğrudan baktığı için 6 boşluklu satırı zaten listeliyordu; Excel'in kendisinin eşleştirdiği büyük/küçük harf farklarını ise sessizce düşürüyordu. Artık aynı cümleyle "N satır yalnız büyük/küçük harfle farklı" diye söylüyor.
- Eşleşme akışı için eklentide otomatik test yok; tarayıcı tarafı `html/test/oz/aykiri.js` ile sınanıyor. **Burada bir test daha yapalım:** eklentide gerçek Excel'de Satışlar → Ürün listesi eşleşme kontrolü bir kez denenmeli.

## 6. Ne gösteriyor

**Copilot (ücretsiz sohbet), 6 sorudan:** 5'i doğru, 1'i yanlış. Yanlış olan, testin asıl tuzağı: yılbaşından beri değişimi aykırı satırla birlikte +%95,4 verdi ve uyarmadı.

- **Copilot'un güçlü yanı:** sorunlar *sorulunca* çok iyi buluyor ve anlatıyor. Yinelenenler, toplam satırı, yazım farkları, bozuk karakter ve aykırı değer, hepsi doğru. Kırılımı yöneticinin diliyle (bölge, kategori) anlattı.
- **Copilot'un zayıf yanı:** hesap yaparken veriyi kendiliğinden kontrol etmiyor. Kullanıcı "veri kalitesi sorunu var mı?" diye sormayı bilmiyorsa yanlış rakamı güvenle alıyor. Ayrıca veri buluta gidiyor, sayının hangi satırlardan geldiği gösterilmiyor ve günlük kullanım sınırı var (bu testte 6. sorudan sonra doldu).
- **Otopano'nun farkı:** kontrolü sormadan, her dosya açılışında yapıyor; sonucu özette söylüyor ("1 aykırı satır hesaba katılmadı"). Veri bilgisayardan çıkmıyor, aynı dosya her seferinde aynı sonucu veriyor, sınır yok.
- **Otopano'nun bu testte zayıf kaldığı yer:** kırılım seçimi (ürün kodu yerine bölge · kategori) ve eşleşme ekranının okurken düzelttiklerini göstermemesi. İkisi de iş listesine alındı.

**Tek cümle:** Copilot iyi bir *soru-cevap* asistanı; Otopano sormayı bilmeyen kullanıcı için de doğru rakamı veren bir *kontrol ve özet* aracı. Bu iki ürün birbirinin yerine değil, birbirinin yanında durur.
