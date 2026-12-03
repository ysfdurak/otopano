# Küp arşivi

Şirket küpü yalnız son iki yılı tutar; yılbaşında en eski yıl küpten düşer. Küp arşivi her çekimi bilgisayardaki bir veritabanına yazar. Küp eski yılı silse de rapor o yılı arşivden getirir.

Tarayıcı sürümü ve Excel eklentisi aynı kurallarla çalışır. İkisinin demo çıktısı bir testle satır satır karşılaştırılır (bkz. [Eşitlik nasıl korunuyor](#eşitlik-nasıl-korunuyor)).

> **Durum (3 Aralık 2026):** Tarayıcıda, LibreOffice'te ve **gerçek Excel'de (Microsoft 365, Windows)** hem Access hem **SQLite ODBC** ile test edildi. Demo iki depoda da beklenen sayıları verdi. Excel'in yazdığı `.sqlite` dosyası tarayıcı motorunun kurduğu veritabanıyla tablo tablo aynı çıktı (5 tablo, 5 analiz sorgusu). Gerçek küp sunucusunda henüz denenmedi; küple ilk gerçek deneme sende: [Denenmeyen adımlar](#gerçek-excelde-ve-küpte-denenmeyen-adımlar).

---

## 1. Ne yapar

| İş | Excel eklentisi | Tarayıcı (HTML) |
| --- | --- | --- |
| Çekileni arşive yazma | Küp panelinde **Uygula ve güncelle** sonrası kendiliğinden. Paneldeki küplere bağlı her PivotTable arşive yazılır. | **Açık tabloyu arşive yaz.** Küpten aldığın düz dökümü aynı kurallarla yazar. Tarayıcı küpe bağlanamaz. |
| Yılı arşivle | Panelde ay alanının satırını seç, **Yılı arşivle**'ye bas, yılı yaz. 12 ay tek tek çekilir ve toplamlar küple karşılaştırılır. | Demoda adım 3. Gerçek küp bağlantısı gerektiği için yalnız eklentide çalışır. |
| Rapor | **Arşiv raporu** sayfası: yıllar tablosu ve satırlar, her satırda *Kaynak* (Küp ya da Arşiv) yazar. | Aynı rapor, ayrıca Excel'e aktarma. |
| Analiz (SQL) | **Arşiv analizi**: 5 sorgu, yalnız SQLite arşivinde çalışır. | Aynı 5 sorgu, metniyle birlikte. |
| Yedek | Her işlemden önce `Yedek\` altına dosya kopyası alınır, en yeni 20 yedek tutulur. | Her yazımdan önce alınır. Bağlı klasörde `Yedek/` altına ya da tarayıcıya kaydedilir, en yeni 20 yedek tutulur. Geri yüklenebilir. |
| Demo | **Arşiv demosu**: ayrı bir demo dosyası açılır, gerçek arşive dokunulmaz. | **Küp arşivi demosu** düğmesi (açılış ekranında da var). |

**Kural farkı yok.** İki sürüm arasında yalnız şu fark var: gerçek küpten çekim ve yılı ay ay arşivleme eklentide yapılır, düz tablodan yazma tarayıcıda yapılır. Bunun nedeni, tarayıcının küp sunucusuna bağlanamaması.

---

## 2. Kayıt mantığı

Her çekim bir **çalıştırmadır**. Her çalıştırma için şunlar kaydedilir: zaman, küp, filtreler, düzen (alan listesi), okunan değer sayısı ve yeni, değişen, kalkan, geri gelen sayıları.

```
çekim ──► normalleştir ──► mevcut kayıtlarla karşılaştır ──► tek işlemde (transaction) yaz
              │                     │
              │                     ├─ anahtar yok              → YENİ: eklenir
              │                     ├─ var, değer aynı          → dokunulmaz
              │                     ├─ var, değer farklı        → güncellenir, günlüğe eski/yeni + zaman
              │                     ├─ "kaynakta yok"tu, geldi  → yeniden aktif, günlüğe "geri_geldi"
              │                     └─ aktifti, bu çekimde yok  → SİLİNMEZ, "kaynakta_yok" işaretlenir
              │                        (yalnız kapsam içindeyse: aynı küp + düzen + bu çekimin filtre değerleri)
              └─ filtre alanları satırın alanlarına eklenir; alanlar ada göre sıralanır
```

**Anahtar** şunlardan oluşur: küp, düzen ve satırdaki bütün `alan=değer` çiftleri. Filtre alanları da çiftlere dahildir. Ölçü başına tek bir değer saklanır. Arşiv geneldir: hangi alanlar ve ölçüler çekildiyse onları saklar, sabit bir sütun yapısı yoktur.

**Kapsam neden önemli:** 2024'ü süzen bir çekim 2025 satırlarını içermez. Kapsam kuralı olmasaydı 2025 satırları "kalktı" sayılırdı. Kapsam, çekimin filtre değerleriyle sınırlıdır.

> **Dikkat:** Satır veya sütun alanında süzdüğün üyeler kapsamdan çıkarılmaz. Bunlar "kaynakta yok" diye işaretlenir, filtreyi kaldırınca geri gelir. Veri kaybolmaz ama raporda geçici olarak *Arşiv* kaynağıyla görünebilir. Dar bir çekim istiyorsan filtreyi **rapor filtresine** koy.

**Satırın yılı:** alanlar ada göre sıralanır, `1900–2099` arasında dört haneli bir yıl veren ilk değer satırın yılıdır (öncesi ve sonrası rakam olmamalı). `2024-01`, `Ocak 2024` ve `2024` değerlerinin üçü de 2024 verir.

### Tablolar

| Tablo | Ne tutar |
| --- | --- |
| `arsiv_calisma` | Her çalıştırma: `run_id, zaman, kup, filtreler, duzen, satir, yeni, degisen, kalkan, geri, tur` (`guncelle`, `yil_arsiv`, `dosya`) |
| `arsiv_anahtar` | Her satır anahtarı: `sid, kup, duzen, rkey, yil` |
| `arsiv_boyut` | Anahtarın alanları ayrı ayrı: `sid, alan, deger` (SQL'de döneme göre gruplamak için) |
| `arsiv_satir` | Ölçü değeri ve durumu: `sid, olcu, deger, durum (aktif / kaynakta_yok), ilk_run, son_run, kalkis_run` |
| `arsiv_gunluk` | Değişiklik günlüğü: `run_id, sid, olcu, eski, yeni, zaman, tur (degisti / kalkti / geri_geldi)` |

### Rapor nasıl birleşir

Rapor düzeni, küpün son *Uygula ve güncelle* çalıştırmasının düzenidir. Rapora şu satırlar girer:

- küpte hâlâ olan (aktif) bütün satırlar,
- küpten kalkmış satırlardan **yılı artık küpte olmayanlar** (ör. 2024).

Yılı küpte olan ama kalkmış satırlar (geçici filtre ya da düzeltme) rapora girmez. Böylece aynı yıl iki kez sayılmaz.

---

## 3. Veritabanı seçimi

| | Tarayıcı | Excel eklentisi |
| --- | --- | --- |
| Ana yapı | **SQLite** (sql.js 1.12.0, SQLite 3.45.2 WebAssembly). HTML dosyasının içine gömülü, kurulum gerekmez. | **SQLite**, bilgisayarda *SQLite3 ODBC Driver* kuruluysa |
| Yedek seçenek | Yok | Sürücü yoksa **Access** (`.accdb`, Microsoft ACE). Kayıt mantığı aynı, SQL analizleri çalışmaz. |
| Dosya | `otopano_arsiv.sqlite` (indir / aç ya da klasöre bağla) | `Belgeler\Otopano Arşiv\otopano_arsiv.sqlite` (ya da `.accdb`). **Arşiv klasörü** komutuyla değiştirilir. |

**Neden SQLite:** Tek dosyadır, sunucu gerektirmez. CTE ve pencere fonksiyonlarını (LAG, SUM OVER, RANK) destekler. Aynı dosya hem tarayıcıda hem eklentide açılır: eklentinin yazdığı `.sqlite` dosyasını tarayıcıda **Arşiv dosyası aç** ile açıp analizleri orada çalıştırabilirsin.

**CSP değişikliği:** WebAssembly derlemesi için tarayıcı sürümünün CSP'sine `script-src 'wasm-unsafe-eval'` eklendi. Bu ayar yalnız WebAssembly derlemesine izin verir, JavaScript `eval` hâlâ kapalıdır. `connect-src 'none'` olduğu için dışarıya bağlantı açılmaz.

---

## 4. Analiz sorguları (SQLite)

Sorgular iki sürümde aynı metindir; test bunu denetler. `:kup`, `:duzen` ve `:alan` parametre olarak verilir. `:alan` dönem alanıdır: düzendeki alanlardan bütün değerleri yıl veren ilki.

| Sorgu | Ne öğretir |
| --- | --- |
| Yıl ve kaynağa göre toplam | `WITH` (CTE) ve `CASE` ile Küp/Arşiv ayrımı |
| Dönemden döneme değişim | `LAG() OVER w`, adlandırılmış pencere (`WINDOW w AS ...`) |
| Yıl içi kümülatif | `SUM() OVER (PARTITION BY ... ORDER BY ...)`, `RANK()` |
| Çalıştırma günlüğü | CTE + `LEFT JOIN`, `SUM(tur = 'degisti')` ile koşullu sayım |
| Değer değişiklikleri | Günlükten eski → yeni, `replace(char(30))` ile okunur anahtar |

Örnek (dönemden döneme değişim):

```sql
WITH donemsel AS (
  SELECT b.deger AS donem, s.olcu, SUM(s.deger) AS toplam
  FROM arsiv_satir s
  JOIN arsiv_anahtar a ON a.sid = s.sid
  JOIN arsiv_boyut b ON b.sid = a.sid AND b.alan = :alan
  WHERE a.kup = :kup AND a.duzen = :duzen
  GROUP BY b.deger, s.olcu
)
SELECT donem, olcu, toplam,
       toplam - LAG(toplam) OVER w AS fark,
       ROUND(100.0 * (toplam - LAG(toplam) OVER w) / LAG(toplam) OVER w, 1) AS yuzde
FROM donemsel
WINDOW w AS (PARTITION BY olcu ORDER BY donem)
ORDER BY olcu, donem
```

---

## 5. Portföy demosu: yılbaşında 2024 nasıl kurtarılır

Demo kurgusal bir satış küpüyle çalışır: 2024–2026, 4 bölge, 3 ürün grubu. Şirket verisi yoktur. Sayılar Park–Miller üreteciyle üretilir. Bu üreteçte tamsayı çarpımı 2^53'ün altında kaldığı için VBA `Double` ile JavaScript birebir aynı sayıyı verir. Zamanlar sabittir, bu yüzden demo her çalıştırmada aynı sonucu verir.

| Adım | Zaman | Ne oluyor | Sonuç |
| --- | --- | --- | --- |
| 1 | 2026-12-01 09:00 | Küp bugün: 2024, 2025, 2026 | 288 değer, 288 yeni |
| 2 | 2026-12-31 18:00 | Ay sonu düzeltmesi (Ege 2026-11 +5, Akdeniz 2025-06 −3 adet) | 4 değişen, günlükte eski/yeni |
| 3 | 18:30–18:41 | Yıl kapanmadan 2024 ay ay arşivlenir | 12 çalıştırma; Adet 8.367 = 8.367, Ciro 6.169.131 = 6.169.131 → tutuyor |
| 4 | 2027-01-02 09:00 | Yılbaşı: küp 2024'ü sildi, Ocak 2027 geldi | 8 yeni, 96 kalkan (silinmedi, işaretlendi) |
| 5 | 2027-01-02 09:05 | Rapor | 148 satır. Küpteki yıllar 2025, 2026, 2027; 2024 arşivden geliyor |

2., 3. ve 4. adımlardan önce arşivin yedeği alınır.

**Mülakatta 5 dakikada gösterim:** Açılış ekranında *Küp arşivi demosu* düğmesine bas ve 5 adımı sırayla çalıştır. 4. adımda "96 kaynaktan kalkan" satırını göster, 5. adımda yıllar tablosundaki *2024 · Arşiv* satırını göster. Sonra *Analizler* bölümünde LAG sorgusunu çalıştır.

---

## 6. Eşitlik nasıl korunuyor

```
html/test/oz/arsiv_motor.js   ──► JS izi  (ADIM / YIL / AY / RAPOR / RYIL / GUNLUK / OZET)
excel/test/ar/runarsiv.py     ──► VBA izi (LibreOffice, bellek deposu)
excel/test/ar/arsiv_esit.py   ──► iki izi satır satır + 5 SQL metnini karşılaştırır → "ESIT"
```

Son sonuç: 122 iz satırı ve 5 sorgu metni aynı.

Bir kuralı değiştirdiğinde iki dosyayı birlikte değiştir: `html/src/arsiv_core.js` ve `excel/src/Otoarsiv.vba`. Ardından `arsiv_esit.py`'yi çalıştır.

```bash
cd html && npm ci --ignore-scripts && python3 build.py
SCR=/tmp node test/oz/arsiv_motor.js          # JS motoru: TAMAM
SCR=/tmp node test/arsiv_ui.js                # arayüz: 18 denetim (demo, rapor, Excel'e aktarma, kalıcılık, yedek, EN, 390 px, konsol)
cd ../excel && python3 build_vba.py
SCR=/tmp python3 test/ar/arsiv_esit.py        # JS = VBA: ESIT
```

### Eklenti tasarımında öğrendiklerimiz (LibreOffice Basic tuzakları)

Testler LibreOffice'te çalışıyor. Aşağıdaki tuzakların çoğu Excel'de sorun çıkarmaz ama testi bozar:

| Tuzak | Belirti | Çözüm |
| --- | --- | --- |
| `If x Then ReDim Preserve a(...)` (tek satır) | Dizi **boşalıyor** (Preserve çalışmıyor) | Blok `If ... End If` |
| `oN` adlı değişken | Modül derlenmiyor (`On` anahtar kelimesiyle aynı) | `opN` |
| `arCn` ile `arCN` | Modül derlenmiyor (VBA büyük/küçük harf ayırmaz, aynı ad) | Benzersiz adlar; testte otomatik denetim |
| Dizi döndüren `Function f() As Long()` | Derlenmiyor | Diziyi `ByRef` dolduran `Sub` |
| `Scripting.Dictionary` yok | — | `Collection` + onaltılık anahtar (Collection büyük/küçük harf ayırmaz) |
| Metin havuzu sınırı (~62K) | Başka testlerde bozuk metinler | Arşiv kullanılmayan testlerde arşiv bildirimleri sınama kopyasından çıkarılır (`drop_ars`) |
| Veri metninin çevrilmesi | İngilizcede "Adet" → "Count" | Arşiv modülü derlemede otomatik çeviriye sokulmaz; arayüz metinleri `T2(tr, en)` ile yazılır |

---

## 7. Gerçek Excel'de ve küpte denenmeyen adımlar

Bu adımlar burada denenemedi: ortamda Windows, Excel, küp sunucusu, ODBC sürücüsü ve Access motoru yok. **İlk gerçek deneme sende.** Önerilen sıra:

| # | Adım | Ne denenmedi | Nasıl denersin | Beklenen |
| --- | --- | --- | --- | --- |
| 1 | Sürücü | **Denendi, 3 Aralık:** SQLite3 ODBC (64 bit) ile ADO bağlantısı, demo, rapor ve 5 analiz sorgusu çalıştı; dosya tarayıcının veritabanıyla aynı | Sürücüyü kur (aşağıda), Excel'de **Arşiv demosu** | Sayfa 5 adımı gösterir; `Belgeler\Otopano Arşiv\Demo\` altında `otopano_arsiv.sqlite` ve `Yedek\` içinde 3 yedek |
| 2 | Access yolu | **Denendi, 3 Aralık:** ADOX ile `.accdb` kuruldu, DDL ve parametreli sorgular çalıştı; demo 288 yeni → 4 değişen → 2024 tutuyor (8.367 / 6.169.131) → 8 yeni, 96 kalkan → 148 satır | — | `Belgeler\Otopano Arşiv\Demo\otopano_arsiv.accdb` ve `Yedek\` içinde 3 yedek |
| 3 | Demo bellekte | İkisi de yoksa | — | Sayfanın sonunda "demo bellekte çalıştı" notu |
| 4 | Küpten çekim | `PivotCell.PivotCellType = 0` (değer hücresi), `RowItems` / `ColumnItems` / `DataField.Caption`, çoklu ölçüde "Değerler" alanının atlanması | Küçük bir PivotTable (1 rapor filtresi, 2 satır alanı, 1 ölçü), **Uygula ve güncelle** | Mesajın sonunda "Arşiv: 1 PivotTable yazıldı…", ikinci basışta "0 yeni, 0 değişen" |
| 5 | Filtre metni | Rapor filtresinin değerinin başlık (caption) olarak okunması | Arşiv raporundaki filtre alanı sütununa bak | `[Tarih].[Yıl].&[2026]` değil `2026` |
| 6 | Yılı arşivle | Ay alanını geçici olarak rapor filtresine taşıma ve geri koyma, `KupApplyOne` ile tek ay ve 12 ay seçme | Panelde ay satırını seç → **Yılı arşivle** → en eski yıl | "Arşiv yılı" sayfası: 12 ay, toplamlar *Tutuyor*. PivotTable eski düzenine döner. |
| 7 | Büyük PivotTable | Hücre hücre okumanın hızı | 5.000+ hücreli PivotTable | Durum çubuğunda ilerleme. Çok yavaşsa düzeni daralt. |
| 8 | Analiz | **Denendi, 3 Aralık** (demo arşivinde): ODBC üzerinden pencere fonksiyonları | **Arşiv analizi** | 5 başlık, her birinin altında sorgu ve sonuç |
| 9 | Tarayıcıda klasör | `showDirectoryPicker` ile klasöre bağlama, `Yedek/` yazma (Chrome / Edge) | Tarayıcıda *Kendi arşivim* → **Arşiv klasörü bağla** | Klasörde `otopano_arsiv.sqlite` ve her yazımda `Yedek/` altına kopya |
| 10 | Eklentinin dosyasını tarayıcıda açmak | Motor düzeyinde denendi (Excel'in dosyası sql.js ile açıldı, rapor ve sorgular aynı); arayüzden açma düğmesi denenmedi | **Arşiv dosyası aç** | Rapor ve analizler eklentideki verilerle |

### Sürücü kurulumu (senin adımların)

1. Office'in bit sayısını öğren: Excel → **Dosya → Hesap → Excel Hakkında**. Başlıkta "64 bit" ya da "32 bit" yazar. Sürücü de aynı bit sayısında olmalı.
2. SQLite ODBC sürücüsü (önerilen): <http://www.ch-werner.de/sqliteodbc/> adresinden 64 bit için `sqliteodbc_w64.exe`, 32 bit için `sqliteodbc.exe` indirip kur. Kurulu olduğunu PowerShell'de denetle:
   ```powershell
   Get-OdbcDriver -Name "SQLite3*"
   ```
3. Sürücü kuramıyorsan (BT izni gerekiyorsa) Access motoru da iş görür. Çoğu Office kurulumunda zaten vardır. Yoksa: <https://www.microsoft.com/en-us/download/details.aspx?id=54920> (Microsoft Access Database Engine 2016 Redistributable, Office ile aynı bit sayısında).
4. Excel'de **Otopano → Küp ve arşiv → Arşiv demosu**. Sonucu 5. bölümdeki tabloyla karşılaştır.
5. Gerçek küpte önce 4. satırı (küçük PivotTable), sonra 6. satırı (Yılı arşivle) dene.

> **Şirket verisi:** Gerçek küp verisini bana yapıştırma. Sorun çıkarsa yalnız ekrandaki hata iletisini ve **Arşiv raporu** sayfasının başlık satırlarını (alan adları) gönder.

---

### Gerçek Excel denemesinden çıkan düzeltmeler (3 Aralık)

- Tam sayılar `186,` gibi sonda ayırıcıyla görünüyordu: tam sayıya `#,##0`, kesirliye `#,##0.##` veriliyor.
- Başlıklar kesiliyordu ("Sum of mo"): sütunlar içeriğe göre genişliyor (en çok 40).
- Rapor ve analiz komutları, arşiv yokken boş bir arşiv dosyası kurup yedek alıyordu: okuma komutları artık dosya kurmuyor ve yedek almıyor.
- SQLite ODBC hesaplanan sütunları (fark, yüzde) metin döndürüyor: analiz sayfasında sayı gibi duran metin sayı olarak yazılıyor.
- Not: Bu düzeltmeden önceki denemede `Belgeler\Otopano Arşiv\otopano_arsiv.accdb` boş olarak oluştu. Sürücü kurulunca bu boş dosya `_silinecek_bos_arsiv.accdb` adıyla kenara alındı; içi boş, silebilirsin. Yeni arşiv SQLite olarak kurulacak.

## 8. Daha iyi olur / sıradaki testler

- **Hız (Excel):** Büyük PivotTable'da hücre hücre `PivotCell` okumak yavaştır. Gerekirse `TableRange1` değerleri ve tekrarlanan etiketlerle toplu okumaya geçilebilir. Önce 7. denemenin süresini ölç.
- **Satır filtresi kapsamı:** Satır veya sütun alanında süzülen üyeler "kalktı" sayılıyor. Sık karşılaşırsan kapsam, görünür üyelerle sınırlanabilir.
- **Access ile `duzen`:** `TEXT(255)` olarak tanımlı. 255 karakteri aşan alan listesinde hata verir; çok alanlı düzenlerde SQLite kullan.
- **Örneklem testi:** Gerçek küpte ilk denemeden sonra bir ayın toplamını küpteki PivotTable toplamıyla elle karşılaştır. Tek bir ay yeter.

---

## 9. Mülakat soruları

1. **Neden satırları silmek yerine "kaynakta_yok" diye işaretliyorsun?** Arşivin amacı küpün kaybettiğini saklamak. Silmek, kurtarmak istediğimiz veriyi yok eder. İşaret ve `kalkis_run` hangi çalıştırmada kalktığını da söyler.
2. **Kapsam kuralı olmasa ne olurdu?** 2024'ü süzen bir çekim diğer yılların bütün satırlarını "kalktı" sayardı. Kapsam, aynı küp ve düzen içinde çekimin filtre değerleriyle sınırlıdır.
3. **Anahtarı nasıl kurdun, neden alanları sıralıyorsun?** Anahtar küp + düzen + sıralı `alan=değer` çiftlerinden oluşur. Ayırıcı olarak ASCII 30/31 kullanılır, bunlar veride geçmez. Sıralama sayesinde PivotTable'da alanların yeri değişse de aynı satır aynı anahtarı alır.
4. **Değişen değeri nasıl anlıyorsun?** Göreli tolerans: `|a−b| ≤ 1e−9 · max(1,|a|,|b|)`. Kayan nokta gürültüsü değişiklik sayılmaz.
5. **Yılı arşivlemede toplamlar neden tutmayabilir?** Ay üyesi eksik olabilir (ör. ayın adı yıl içermiyor), küpte ay düzeyinde olmayan düzeltmeler olabilir ya da ölçü toplanamaz türde olabilir (ortalama, oran, tekil sayım). Bu yüzden sonuç her ölçü için ayrı gösterilir.
6. **Toplanamayan ölçüler (oran, tekil sayım) ne olur?** Arşiv değeri olduğu gibi saklar, sorun yok. Raporun yıl toplamı ve ay karşılaştırması ise bu ölçülerde anlamsızdır. Böyle ölçüleri ayrı düzende arşivlemek ya da pay/payda olarak çekmek gerekir.
7. **Neden SQLite, neden Access yedek?** SQLite tek dosyadır, sunucu gerektirmez, CTE ve pencere fonksiyonlarını destekler, tarayıcıda da açılır. Access çoğu şirket bilgisayarında hazırdır ama pencere fonksiyonu yoktur.
8. **Tarayıcıda SQLite'ı nasıl çalıştırdın, güvenlik ne oldu?** sql.js WebAssembly'si HTML'nin içine base64 olarak gömülü. CSP'ye yalnız `'wasm-unsafe-eval'` eklendi; `eval` ve dış bağlantı kapalı kaldı.
9. **Yedek ne zaman alınıyor, neden bağlantıdan önce?** Her işlemden önce, dosya kapalıyken kopyalanır. Açık bağlantıdayken kopyalamak yarım yazılmış bir dosya üretebilir. En yeni 20 yedek tutulur.
10. **Yazım neden tek işlem (transaction)?** Yarıda kalan bir çekim arşivi yarım bırakmasın diye. Hata olursa `ROLLBACK` yapılır ve arşiv önceki hâlinde kalır.
11. **İki dilde (JS ve VBA) aynı mantığı nasıl garanti ettin?** Aynı demo iki tarafta çalışır. İzler satır satır karşılaştırılır, SQL metinleri de karşılaştırılır. Kural değişikliği iki dosyada birlikte yapılır ve test "ESIT" demeden bitmiş sayılmaz.
12. **Sentetik veriyi nasıl tekrarlanabilir yaptın?** Park–Miller üreteci ve sabit zamanlar kullanıldı. Çarpım 2^53'ün altında kaldığı için VBA `Double` ile kesin sonuç verir.
13. **Rapor bir yılı iki kez sayabilir mi?** Hayır. Kalkmış satır, yılı küpte hâlâ varsa rapora girmez. Arşivden yalnız küpte artık olmayan yıllar gelir.
14. **LAG ile SUM OVER farkı ne?** `LAG` bir önceki satırın değerini getirir (dönemden döneme fark). `SUM OVER (ORDER BY)` o satıra kadar olanların toplamıdır (kümülatif). İkisi de satırları birleştirmeden yan sütun üretir.
15. **CTE neden kullanılır?** Sorguyu adlı adımlara böler, okunurluğu artırır ve aynı ara sonuç tekrar kullanılabilir. Burada önce dönem toplamları çıkarılıyor, sonra pencere fonksiyonu uygulanıyor.
16. **Bu tasarım nerede zorlanır?** Çok büyük PivotTable (hız), sık değişen düzen (her düzen ayrı anahtar alanı açar) ve aynı küpü farklı bilgisayarlarda ayrı arşivleyen kişiler (tek doğru kaynak yok).
