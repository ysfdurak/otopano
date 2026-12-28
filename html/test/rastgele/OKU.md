# Rastgele dosya denemesi: "doğru sayıyı mı seçti?"

Öteki testler programın dosyayı *okuyabildiğini* sınar. Bu deneme programın *doğru sayıyı seçtiğini* sınar:
her dosya üretilirken hangi sütunun kimlik, hangisinin toplanan ölçü, hangisinin toplanmaz sayı olduğu yanına yazılır
(`*.json`), sonra programın okuyuşu (`ozRoles()`) bununla karşılaştırılır.

```bash
cd html/test/rastgele
python3 uret.py dosyalar 160                 # 16 tür, 9 - 190 bin satır; başlık adı, sütun sırası, boş hücre, metin sayı, toplam satırı rastgele
python3 uret_dogrula.py dogrula              # kural yazarken bakılmayan küme: 4 ayrı tür + eski türlerin yeni dosyaları
CHROME=/usr/bin/google-chrome python3 kos.py dosyalar sonuc.json && python3 ozetle.py sonuc.json
OTO=file:///yol/eski/Otopano.html python3 kos.py dogrula eski.json   # başka bir sürümle karşılaştırmak için
```

Üretilen dosyalar depoya girmez (220 MB). Tohum sabittir; aynı komut aynı dosyaları üretir.

## 25 Aralık 2026 ölçümü (özetin ana sayısı yanlış olan dosya)

| Küme | 1.2.0 | Değerden sınama eklenince |
|---|---|---|
| 160 dosya, 16 tür (kurallar bunlara bakılarak yazıldı) | 61 | 12 |
| Aynı türlerin yeni 80 dosyası | 31 | 7 |
| Hiç bakılmayan 4 tür, 40 dosya (hastane, filo, kütüphane, spor salonu) | 39 | 16 |

Soran ekran eklenince (`conf`): 280 dosyada sormadan yanlış 4, ilk açılışta soru 108 (77'sinde tahmin zaten doğruydu). `kos.py` her dosya için `conf` yazar.

**Kural yazarken dürüst kalmak için:** `dogrula` kümesine bakarak kural eklenmez. Orada kalan hatalar (oda numarası,
bekleme süresi) değerden ayırt edilemeyen durumlardır; çözümü kural değil, programın emin olmadığında sormasıdır.

Sert hata türleri ve ne demek oldukları `kos.py › degerlendir` içindedir.
