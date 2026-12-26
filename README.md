# Otopano

**Excel raporunu olduğu gibi okur, tek sayfalık yönetici özetine çevirir ve raporundaki toplamların tutup tutmadığını denetler. Veri bilgisayarından çıkmaz.**

![Otopano, toplamı tutmayan bir raporda hatalı satırları nedeniyle gösteriyor](tanitim/denetim_tr.png)

Kısa tanıtım (22 sn): [Türkçe](tanitim/otopano_tr.mp4) · [English](tanitim/otopano_en.mp4)

## Farkı ne

1. **Raporu önce düzeltmen gerekmez.** Yaygın araçlar (Excel'deki Copilot ve Verileri Çözümle dahil) tek satır başlıklı, birleştirilmiş hücresiz, ara toplamsız bir tablo ister ([Microsoft'un koşulları](https://support.microsoft.com/en-us/office/analyze-data-in-excel-3223aab8-f543-4fda-85ed-76bb0295ffc4)). İnsanların elindeki dosya ise rapordur. Otopano raporu olduğu gibi okur.
2. **Raporun kendisini denetler.** Yazan her genel toplam, ara toplam ve satır toplamı satırlardan yeniden hesaplanır. Tutmuyorsa hangi hücre ve neden, söyler: "7. satırdaki sayı metin olarak yazılmış; Excel toplamına girmemiş."
3. **Her sayının kaynağı görünür.** Karta tıklayınca hesap ve satırların kendisi çıkar. Yapay zekâ tahmini yoktur; aynı dosya her zaman aynı sonucu verir.
4. **Dosya hiçbir yere gitmez.** Sayfanın güvenlik politikası dışarıya bağlantıyı yasaklar. Üyelik ve kurulum yoktur.

Elindeki tablodan (Excel ya da CSV) hazır pano ve tek sayfalık yönetici özeti çıkarır. Önce değerlere bakar: hangi sütunun tarih, ölçü, plan, kırılım ya da kimlik olduğunu verinin kendisinden anlar. Sütun adı yalnız ipucudur: değeri aynı role uyan sütunlar arasında sırayı belirler ya da değer kontrolü tek başına yetmediğinde (ör. adı Hedef olan ama ilişkisi zayıf sütun) daha gevşek bir kontrolü yeterli kılar. Adı ne olursa olsun, değeri role uymayan sütun seçilmez; bu yüzden "Sütun1, Sütun2" gibi adlarla da aynı pano kurulur. İki biçimi var, ikisi de aynı işi yapar:

| | Ne | Nasıl açılır |
| --- | --- | --- |
| **Tarayıcı** | `dist/Otopano.html`, tek dosya | Çift tıkla, dosyanı sürükle. Kurulum ve internet gerekmez. |
| **Excel eklentisi** | `dist/Otopano.bas` → `Otopano.xlam` | Kurulum: paketteki `Kur.cmd` (çift tıkla); ayrıntı `excel/kurulum/OKU-BENI.txt` |

Türkçe ve İngilizce çalışır (tarayıcı ve Office diline göre kendiliğinden, elle de değiştirilebilir).

**Nerede ne var:** Tarayıcıda ve Excel şeridinde aynı beş başlık: **Pano**, **Özet**, **Veriyi düzelt** (veri kontrolü, eşleşme kontrolü, tekrarlar ve farklar), **Formül ve araçlar** (formüller, araçlar, senaryolar, enflasyon ve bütçe) ve **Küp arşivi**. Aradığını bulamazsan **"Ne yapmak istiyorsun?"** kutusuna yaz (ör. düşeyara, yinelenen). Ayrıntı: [docs/KULLANICI_GOZUYLE.md](docs/KULLANICI_GOZUYLE.md).

**Sayının ne olduğuna değerden bakar; emin değilse sayı yazmaz.** Tarayıcı sürümünde özet kayıt sayısıyla açılır ve adaylar üstte tek dokunuşla seçilir; eklenti sorar. Sicil, müşteri numarası, posta kodu ve doğum yılı toplanmaz; banka bakiyesi ve sayaç endeksi gibi birikimli sayılar ana sayı olmaz. Program ana sayıdan emin değilse özeti kurmadan önce adayları gösterip sorar (tarayıcıda her adayın özeti nasıl başlatacağı ve dosyadan üç satır da görünür); seçimin o sütun adı için hatırlanır. Dönemler arası değişim verinin kendi olağan oynamasına göre tartılır; dönem başına kayıt çok azsa karşılaştırma kurulmaz.

**Rapor biçimindeki tabloyu da okur.** İnsanların elindeki Excel çoğu zaman veri listesi değil rapordur. Şunlar kendiliğinden düzeltilir ve ne yapıldığı söylenir (tarayıcıda *Veriyi düzelt > Veri kontrolü*, eklentide onay penceresi):

- ayları, çeyrekleri ya da yılları **yan yana** duran tablo (altında Plan/Fiili gibi ikinci başlık olsa da) satırlara çevrilir,
- **iki satırlı başlık** birleştirilir, **birleştirilmiş** ya da yalnız ilk satırda yazan değerler alttaki satırlara da sayılır,
- **her ayı ya da şubesi ayrı sayfada (ya da dosyada)** olan kitap birleştirilir; sayfa adındaki ay dönem olur,
- **bir sayfada birden çok tablo** varsa her biri ayrı özetlenir; aynı başlıkla tekrar eden parçalar (şube şube) tek tabloda toplanır,
- **farklı para birimleri** toplanmaz: birim ayrı bir sütunda, hücrenin içinde ya da Excel biçiminde olsa da ayrılır,
- **yan yana anket soruları** satıra çevrilir, puanların ortalaması alınır; "Hafta 36" ve 1..31 gün başlıkları dönem olarak okunur,
- "Toplam" sütunu, "Genel Toplam" ve "Marmara Toplamı" satırları iki kez sayılmaz,
- metin olarak yazılmış sayılar (754.000,00 TL) ve 7:30 gibi süreler sayıya çevrilir (süre dönüşümü yalnız tarayıcıda),
- yaş, puan, oran gibi toplanınca anlamı kalmayan ölçülerin **ortalaması** alınır.

Excel eklentisi bunların hiçbirini senin sayfana yazmaz; sonuç "(düz)" ya da "(temiz)" adlı yeni sayfada durur.

Tarayıcıda dosya açmadan da başlanır: Excel'de tabloyu kopyala, Otopano'da Ctrl+V.

Özet sayfasında:

- **Dikkat edilecekler:** her grup kendi geçmişiyle karşılaştırılır ("3 aydır düşüyor", "son 12 ayın en düşüğü", "bu dönem hiç kayıt yok"); değişimler yüzdeye göre değil tutara göre sıralanır. Bitti ya da İptal yazan işler gecikmiş sayılmaz.
- **Başlık ve yorum:** kendi başlığını ve yorumunu yaz; Excel, PDF, görsel ve kopyalanan metne girer. **Metni kopyala** özeti e-postaya ya da Teams'e yapıştırılacak düz metin yapar. (Eklentide başlık B1 hücresine yazılır.)

- **Tek sayfa çıktı:** tarayıcıda "Tek sayfa PDF" (A4'e sığar) ve "Görsel indir" (PNG); Excel'de özet sayfası tek sayfaya ayarlıdır, şeritte "PDF olarak kaydet".
- **Bu sayı nereden geldi?** Karta tıklayınca hesap (hangi dönem, kaç satır, hangi sütunun toplamı) ve satırların kendisi görünür. Excel'de her kartın altında "Hesap" satırı, şeritte "Satırları göster" (veri sayfasını özetin dönemine göre süzer).
- **Elle hedef:** veride plan sütunu yoksa bu dönemin hedefi girilir; kart ve cümle hedefe göre hesaplanır (Excel'de sarı hücre).
- **Dağınık veri:** `ERROR`, `UNKNOWN`, `n/a`, `#YOK` gibi işaretler boş sayılır; sayı sütunundaki birkaç bozuk hücre sütunu bozmaz. Satış ya da işlem günlüğü (her satırda tekil kimlik, tarih günlerin çoğunu kapsıyor) kalem listesiyle karışmaz.
- **Okunur grafik:** çubuklarda ve 13 noktaya kadar çizgide değer etiketleri; ay adları rapor dilinde yazılır (Windows dilinden bağımsız).
- **Geçen sefer:** aynı sütun yapısındaki dosya yeniden açılınca önceki özetin ana sayısı yanında gösterilir ve özette yaptığın düzeltmeler yeniden uygulanır.

## Küp arşivi

Şirket küpü yalnız son yılları tutuyorsa eski yıl yılbaşında küpten düşer. Küp arşivi her çekimi bilgisayardaki bir SQLite dosyasına yazar. Yeni satırlar eklenir, değişen değerler eski ve yeni hâliyle günlüğe yazılır, küpten kalkan satırlar silinmez, işaretlenir. Rapor küpteki yıllarla arşivdeki eski yılları birleştirir ve her satırda kaynağı yazar. Her işlemden önce arşivin yedeği alınır. Tarayıcıda ve eklentide kurallar aynıdır. Ayrıntılar, demo, analiz sorguları ve denenmeyen adımlar: [docs/ARSIV.md](docs/ARSIV.md).

## Verin nerede kalır

- **Tarayıcı sürümü dışarıya hiçbir istek göndermez.** Dosya bilgisayarında okunur ve işlenir. Sayfanın içerik güvenlik politikası (CSP) dışarıya bağlantıyı tarayıcı düzeyinde yasaklar (`connect-src 'none'`, `default-src 'none'`); yalnız dosyanın kendi betikleri (SHA-256 özetleriyle) çalışır. Yazı tipi ve kitaplıklar dosyanın içindedir.
- Kullanım ölçümü, analitik ya da telemetri **yoktur**.
- **Küp arşivi:** Tarayıcıda arşiv bu tarayıcıda (IndexedDB) ya da senin bağladığın klasörde `otopano_arsiv.sqlite` olarak durur; yedekler `Yedek/` altına yazılır. Eklentide arşiv `Belgeler\Otopano Arşiv` klasöründedir (SQLite, sürücü yoksa Access), yedekler `Yedek\` altına yazılır (son 20). Arşivde küpten çekilen alanlar ve değerler bulunur; bu klasörü şirket verisi gibi koru.
- Tarayıcıda yalnız ayarlar saklanır (`localStorage`, aynı bilgisayarda): pano düzeni, yer imleri, senaryolar, dil ve tema; özet için elle girdiğin hedefler, yazdığın başlık ve yorumlar, önceki özetin ana sayısı (tarih, dönem, tek bir toplam, dosya adı), ana sayı olarak seçtiğin sütunların adı ve nasıl hesaplanacağı (toplam ya da ortalama). Veri satırları saklanmaz; ayarlarda sütun adları ve seçtiğin süzgeç değerleri (ör. bir şehir adı) bulunabilir.
- Excel eklentisi internete bağlanmaz. Windows kayıt defterinde (`HKCU\Software\VB and VBA Program Settings\Otopano`) yalnız dil, eski Excel modu, şablon eşleştirmesi ve önceki özetin ana sayısı (tarih, dönem, tek bir toplam, kitap adı) tutulur ayrıca ana sayı olarak seçtiğin sütunların adı ve hesap türü; kaydettiğin senaryolar eklentinin yanındaki `%APPDATA%\Microsoft\AddIns\Otopano_Senaryolar` klasörüne dosya olarak yazılır.

| Konu | Tarayıcı | Excel eklentisi |
| --- | --- | --- |
| Veri nerede işlenir | Bu bilgisayardaki tarayıcı | Bu bilgisayardaki Excel |
| Dışarıya giden | Hiçbir şey | Hiçbir şey |
| Saklanan | Ayarlar: düzen, yer imleri, senaryolar, elle hedefler, özet başlığı ve yorumları, önceki özetin ana sayısı; içinde sütun adları ve süzgeç değerleri olabilir (tarayıcı kaydı). Küp arşivi kullanılırsa arşiv ve yedekleri (IndexedDB ya da seçilen klasör) | Dil, eski Excel modu, şablon eşleştirmesi, önceki özetin ana sayısı (kayıt defteri); senaryo dosyaları (eklenti klasörü); küp arşivi kullanılırsa `Belgeler\Otopano Arşiv` |
| Yönetici yetkisi | Gerekmez | Gerekmez (kullanıcı klasörüne kurulur) |

## Güvenlik önlemleri

- İçerik güvenlik politikası ve `no-referrer`; satır içi olay işleyicisi ve `eval` yok. Gömülü SQLite (WebAssembly) için yalnız `'wasm-unsafe-eval'` açık; dış bağlantı yine kapalı.
- Arşiv SQL'i parametrelidir (tarayıcıda sql.js bağlama, eklentide ADO parametreleri); yazım tek işlemde (transaction) yapılır.
- Dosya boyutu sınırı (200 MB) dosya okunmadan önce. Excel dosyası açılmadan önce her parçası akışla açılıp gerçekten çıkan bayt sayılır; 800 MB'ı ya da 20.000 parçayı aşan dosya reddedilir (zip bombası).
- Kullanıcı metni ekrana yalnız `textContent` ile yazılır.
- CSV dışa aktarımında `=`, `+`, `@`, `-` ile başlayan metinlere `'` eklenir (Excel formül enjeksiyonu).
- Başkasından gelen senaryo dosyası en çok 1 MB, biçimi denetlenir. Excel eklentisinde senaryo yalnız izinli komutları çalıştırır ve hücreye `=C2` gibi basit başvuru dışında formül yazamaz.
- Excel eklentisi kabuk komutu çalıştırmaz, internetten dosya indirmez; yalnız kendi geçici dosyalarını, arşivin 20'den eski yedeklerini ve demo arşivini siler.

Bir açık bulursanız: iletisim@ysfdurak.com

## Geliştirme

```bash
# Tarayıcı sürümü
cd html && npm ci --ignore-scripts && python3 build.py      # → html/dist/Otopano.html
# Excel eklentisi
cd excel && python3 build_vba.py                            # → excel/dist/Otopano.bas
```

Testler `html/test` (Playwright) ve `excel/test` (LibreOffice ile VBA) altındadır. Betikler yolları depo köküne göre bulur, her makinede çalışır; eklenti denemeleri LibreOffice'in `python3-uno` paketini ister. `html/test/esit_ozet.js` ile `excel/test/ar/esit_ozet.py` aynı beklenen dosyaya bakar: web ve eklenti farklı sayı verirse biri kırmızı olur. Sürüm ve tarih `html/package.json`'dadır; `dist` değişip sürüm artmazsa CI durur (`tools/surum-kontrol.mjs`). Otomatik derleme (GitHub Actions) iki ürünü derler, CSP'yi ve dış adresleri denetler, `rapor.js`, `rapor2.js`, `denetim.js` (600 rastgele raporda yanlış alarm denemesi), `gercek.js` (gerçek dosyalarda görülen düzenler), `hoyrat.js` ve `sade.js` ekran testlerini, eklenti için LibreOffice'te `excel/test/ar/runduz.py` sınamasını çalıştırır. `runoz.py` elle çalıştırılır.

Yayın: `node tools/yayin.mjs` → `yayin/` (Cloudflare, `wrangler.jsonc`). İndirilebilir paket: Actions → **Paket**. Kurulum: [KURULUM.md](KURULUM.md).

## Lisans

Bu proje [PolyForm Shield 1.0.0](LICENSE.md) lisansıyla yayınlanır. Kaynak kodu açıktır, ancak resmi anlamda bir "açık kaynak" lisansı değildir.

- **Serbest:** Kişiler, okullar ve şirketler kendi işlerinde ücretsiz kullanabilir, değiştirebilir ve kendi bilgisayarlarına kurabilir. İzin almak gerekmez.
- **Yazılı izin gerekir:** Yazılımı satmak, adını değiştirip ürün gibi sunmak ya da bununla (ücretsiz olsa bile) rakip bir ürün veya hizmet sunmak.
- **Garanti yok:** Yazılım olduğu gibi sunulur. Bağlayıcı olan İngilizce lisans metnidir.
- Üçüncü taraf bileşenler (SheetJS, Chart.js, Schibsted Grotesk yazı tipi, JsBarcode, qrcode-generator, TopoJSON, harita verileri) kendi lisanslarına tabidir.

Kurumunuzda kullanıyorsanız haber verirseniz sevinirim: kurulumda yardımcı olabilir, kurumunuza özel ihtiyaçları birlikte değerlendirebiliriz. İletişim: iletisim@ysfdurak.com

### Kurum içi kurulum

Sunucu gerekmez. Tarayıcı sürümü tek dosyadır: ortak klasöre ya da intranete konabilir. Excel eklentisi için `excel/kurulum` klasöründeki `Kur.cmd` kullanıcı klasörüne kurar, yönetici yetkisi istemez; BT isterse `Otopano.xlam` dosyasını grup ilkesiyle dağıtabilir.

---

## English

Otopano turns a table (Excel or CSV) into a ready dashboard and a one-page executive summary. It reads the values first; column names are only hints that break ties between columns whose values fit the same role. Two forms with the same features: a single HTML file (`dist/Otopano.html`, no install, no internet) and an Excel add-in (`dist/Otopano.bas`, setup in `excel/kurulum/OKU-BENI.txt`). Turkish and English.

**Cube archive:** every pull from an OLAP cube is written to a local SQLite file (Access as a fallback in the add-in). New rows are added, changed values are logged with old and new values, rows that leave the cube are flagged, never deleted. A backup is taken before every write. The report merges the cube's years with older years kept only in the archive and labels each row's source. See [docs/ARSIV.md](docs/ARSIV.md) (Turkish).

**Reads report layouts too:** months, quarters or years placed side by side become rows (also with a second heading such as Plan/Actual), two-row headings are joined, merged cells are filled, subtotal rows and total columns are not counted twice, numbers stored as text are converted, and ages, scores and rates are averaged instead of summed. The add-in never writes to your sheet; results go to a new “(tidy)” or “(clean)” sheet. In the browser you can also paste a table copied from Excel, set your own title and note, and copy the summary as text.

The summary page gives a one-page PDF and a PNG image, shows where each number comes from (the calculation and the rows behind it; in Excel a "Calc" line under each card and a "Show rows" command), takes a manual target when the data has no plan column, and, when a file with the same columns is opened again, shows last time's main number next to today's and reapplies your corrections.

Messy data is handled: markers such as `ERROR`, `UNKNOWN`, `n/a` count as blanks, a few broken cells do not spoil a numeric column, and a sales or transaction log is not mistaken for an item list. Charts carry value labels, and month names follow the report language, not the Windows language.

**Where your data stays:** the browser version sends nothing anywhere. Its Content Security Policy blocks all network connections at browser level; only the file's own hashed scripts run. No analytics or telemetry. Only settings are kept in the browser's local storage (layout, bookmarks, scenarios, language, theme, manual targets and the previous summary's main number); data rows are not, though settings may contain column names and chosen filter values. The Excel add-in never connects to the internet; it keeps language, old-Excel mode, template mapping and the previous summary's main number in the user's registry, and saved scenarios as files next to the add-in.

**Security:** CSP and no-referrer; 200 MB file limit before reading; Excel files are stream-unpacked and counted before parsing (800 MB / 20,000 parts, zip-bomb guard); user text is written with `textContent`; CSV export guards against formula injection; imported scenarios are size- and schema-checked, and in the add-in may only run allow-listed commands and cannot write arbitrary formulas.

### License (English)

Released under [PolyForm Shield 1.0.0](LICENSE.md). The source is available, but this is not an OSI "open source" licence.

- **Free:** individuals, schools and companies may use it in their own work, change it and run it on their own computers. No permission needed.
- **Needs written permission:** selling it, rebranding it as a product, or providing a product or service that competes with it (even free of charge).
- **No warranty:** provided as is. The English licence text is binding.
- Third-party components keep their own licences.

Using it in your organisation? I'd be glad to hear from you: I can help with setup and look at your organisation's needs together. Contact: contact@ysfdurak.com
