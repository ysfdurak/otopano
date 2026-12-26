# Açık veri denemesi: gerçek dosyalarda "doğru sayıyı mı seçti?"

`rastgele/` kümesindeki dosyaları biz üretiyoruz; kendi varsayımlarımızı taşır. Bu küme başkalarının yayımladığı
gerçek veridir: banka, sigorta, istihdam, hastane, üretim, kalite, depo ve hiç beklenmeyen alanlar (deprem, beyzbol,
kemirgen sayımı, seçim tahmini, polis kayıtları). Dosyalar depoya konmaz (~600 MB, lisansları ayrı).

```bash
cd html/test/acik_veri
./indir.sh                                         # 98 dosya, hepsi GitHub'daki açık derlemelerden
ls -Sr dosyalar/* > liste.txt
CHROME=/usr/bin/google-chrome python3 kos.py liste.txt sonuc.jsonl 300   # dosya başına süre sınırı 300 sn
```

python3 puan.py sonuc.jsonl                         # dogru.tsv'deki kabul edilen cevaplarla karşılaştırır
./indir.sh liste_yeni.tsv dosyalar_yeni            # ikinci küme (47 dosya); puanlarken ANAHTAR=dogru_yeni.tsv
```

`kos.py` yalnız programın okuyuşunu kaydeder. `dogru.tsv` her dosya için kabul edilen cevapları tutar (`#` kayıt sayısı, `Ad` toplam,
`Ad:mean` ortalama, `~` tartışılır); `puan.py` programın **emin olduğu** seçimi bununla karşılaştırır. `hakem.tsv` 25 Aralık'taki elle
kararlardır (25 yanlış); anahtarla aynı koşu 23 yanlış verir, aradaki iki dosya anahtarda "tartışılır" sayıldı.

```text

**Hakem notu.** 25 Aralık 2026 kararlarını Claude verdi; kullanıcının gözünden geçmedi. "Y" yalnız yöneticiye yanlış
bir cümle söyleten seçimlere verildi (numara, koordinat, birikimli toplam, ölçüm toplamı).

## 26 Aralık 2026: kanıt kuralı ve güvenli açılış (1.3.0 dalı, yalnız tarayıcı sürümü)

Program artık bir sayıyı ancak kanıtı varsa manşete yazar: adı toplanan bir ölçü diyor, çarpım ya da plan ilişkisi var, dosyadaki tek
tutar benzeri sütun o, ya da her dönemde tek satır olan düz bir zaman serisi. Kanıt yoksa soru sormaz; özet kayıt sayısıyla açılır,
adaylar üstte tek satırda durur.

| 98 dosya (kurallar bunlara bakılarak yazıldı) | Önce | Sonra |
|---|---|---|
| Emin ve doğru | 31 | 27 |
| Emin, tartışılır | 19 | 11 |
| **Emin ve yanlış** | **23** | **2** |
| Emin değil (önce soru, şimdi kayıt sayısıyla açılış) | 25 | 58 |

| 47 yeni dosya (cevapları program çalıştırılmadan yazıldı) | Önce | İlk ölçüm | Üç düzeltmeden sonra |
|---|---|---|---|
| Emin ve doğru | 15 | 7 | 9 |
| Emin, tartışılır | 8 | 3 | 3 |
| **Emin ve yanlış** | **12** | **3** | **1** |
| Emin değil | 12 | 34 | 34 |

Dürüst sayı ortadaki sütundur: kurallar bu dosyalar görülmeden yazılmıştı. Çıkan üç hatadan ikisi düzeltildi ("count" öneki `county`
sütununu ölçü saydırıyordu; doğum yılı tek aday sayılmıştı), biri duruyor (kişi başı gelirin toplanması).

**Bedeli.** Emin olmadığı dosya sayısı iki katından fazla arttı: 98 dosyada 58, yeni kümede 34. Bunların 31'inde (yeni kümede 21) asıl
sayı belliydi; üstteki ilk aday 22'sinde (9), ilk üç adaydan biri 26'sında (16) doğru. Türkçe adlı üretilmiş dosyalardan 93'lük
örneklemde emin ve doğru 57'den 50'ye indi, emin ve yanlış 2'den 0'a.

**Kalan iki yanlış** addan yanılıyor: yoğun bakımdaki hasta sayısı (`totalIntensiveCare`, bir düzey) aylar boyunca toplanıyor; okul
başına öğrenim ücreti (`cost_tuition_out`) toplanıyor.

**Yeni sınamalar neyi yakaladı:** birim başına hiç azalmayan sayı (ilçe vakası, ülke vakası), tarihle birlikte hiç azalmayan sayı, adı
enlem ya da boylam diyen koordinat çifti, bir kırılımı tek başına belirleyen numara, hesap başına bakiye, `930101` ve `1982 Apr`
tarihleri, yıl/ay/gün ayrı sütunlar, dönem olan yıl sütunu, tarih adlı başlık satırı, uzak düşen birkaç tarih.

**Eklenti (aynı gün taşındı).** Kanıt kuralı, aday sırası, yan kartlar ve üç sınama (tarihle ya da birim başına hiç azalmayan sayı,
adı enlem/boylam diyen koordinat) Excel eklentisinde de var (`excel/src/Otooz.vba`). Eklentide seçenek satırı yok: emin değilse
özeti kurmadan önce metin kutusuyla sorar. Excel biçimine çevrilmiş 23 gerçek dosyada iki ürünün "emin mi" kararı 23'ünde aynı
(LibreOffice'te; üçünde deneme düzeneği özet sayfasını kuramadı, karar yine aynıydı). **Eklentide henüz olmayanlar:** `930101` ve
`1982 Apr` tarihleri, yıl/ay/gün sütunları, dönem olan yıl sütunu, tarih adlı başlık satırı, uzak tarihlerin ayıklanması, bir kırılımı
belirleyen numara ve hesap başına bakiye sınaması. Bu dosyalarda iki ürün farklı davranabilir. Gerçek Excel'de denenmedi.

## 25 Aralık 2026 ölçümü (1.3.0 dalı)

| | Dosya | Pay |
|---|---|---|
| Doğru ya da kabul edilir | 30 | %31 |
| Tartışılır | 18 | %18 |
| Sordu | 25 | %26 |
| **Sormadan yanlış** | **25** | **%26** |

Aynı gün üretilmiş 280 dosyada sormadan yanlış 4'tü (%1,4). Aradaki fark programın değil, ölçümün dersi: üretici
her sütuna "toplanan ölçü", "kimlik" gibi temiz bir rol veriyordu; gerçek veride sütunların çoğu ölçüm, oran, kod ya
da stok değeridir ve toplamı anlamsızdır.

**Sormadan yanlışların nedeni (25 dosya)**

| Neden | Dosya | Örnek |
|---|---|---|
| Ölçüm, oran ya da puan toplandı | 9 | Fırtına basıncı, şarapta kükürt, öğrenim ücreti, 75. yüzdelik maaş |
| Numara ya da kod toplandı | 8 | Uçuş numarası "54 milyon", sipariş numarası, hastane numarası; üçü başlıksız dosya |
| Birikimli ya da stok değer toplandı | 4 | İlçe başına birikimli vaka "2,42 milyar", yıllar üst üste GSYH, aylık istihdam |
| Koordinat toplandı | 2 | Boylam (iki dosya) |
| Başlık ya da yapı okunamadı | 2 | Tarih adlı 1.143 sütun başlığı kayboldu; yıl/ay/gün/saat ayrı sütunlarda |

**Ayrıca görülenler**
- Tarih okunmayan biçimler: `1982 Apr`, `1939 Jan`, `930101` (YYAAGG, gerçek banka dökümü), ayrı yıl/ay/gün sütunları,
  yalnız `Year` sütunu. Altı dosyada dönem kurulamadı; dördünde onlarca yıl tek toplama döküldü.
- Boş il hücreleri "birleştirilmiş hücre" sanılıp üstteki değerle dolduruldu (290 satırın 198'i).
- Yarım son dönem: satış kalemlerinde "Haz 2025, geçen yıla göre %99,1 düşük".
- Ana sayı doğruyken yan kartlarda numara ya da `YYAAGG` tarih toplandı (4 dosya).

**Dayanıklılık (sayı seçiminden bağımsız)**
- 98 dosyanın hepsi açıldı; çökme ve betik hatası yok.
- En büyükler: 2,5 milyon satır (105 MB) 74 sn, 1,5 milyon satır 28 sn, 1,4 milyon satır 92 sn, 430 bin satır × 67 sütun 80 sn.
- En genişler: 1.147 sütun 7 sn, 116 sütun × 84 bin satır 39 sn.
- 129 sıra dışı Excel dosyası (readxl, tidyxl, unpivotr test dosyaları: parolalı, boş, grafik sayfalı, 1900 artık yılı,
  birleşik başlıklı): 116'sı açıldı, 13'ü açık bir iletiyle reddedildi (boş ya da parolalı), betik hatası yok.

**Ulaşılamayanlar.** Bu ortamdan yalnız GitHub'a erişilebildi. TÜİK, BDDK, SGK, Sağlık Bakanlığı, UCI, data.gov ve
Kaggle dosyaları (ör. SECOM yarı iletken kalite verisi, DataCo tedarik zinciri) alınamadı; Türkçe başlıklı gerçek kurum
tablosu bu kümede yok. Kullanıcının bilgisayarından indirilip `dosyalar/` altına konursa aynı betik onları da koşar.
