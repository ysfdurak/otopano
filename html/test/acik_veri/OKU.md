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

`kos.py` yalnız programın okuyuşunu kaydeder; doğrusu dosyada yazmadığı için kararı insan verir. Kararlar `hakem.tsv`
içindedir: **D** doğru ya da kabul edilir, **T** tartışılır, **Y** sormadan yanlış, **S** sordu.

**Hakem notu.** 25 Aralık 2026 kararlarını Claude verdi; kullanıcının gözünden geçmedi. "Y" yalnız yöneticiye yanlış
bir cümle söyleten seçimlere verildi (numara, koordinat, birikimli toplam, ölçüm toplamı).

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
