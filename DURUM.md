# Durum

Bu tablo projenin şu anki gerçek durumudur; ayrıntı `docs/PROJE.md`'dedir.
Her sürümde ya da doğrulamada güncellenir; `tools/durum-kontrol.mjs` CI'da tutarlılığını denetler (şablon: ysfdurak.com/sablonlar/durum).

| Alan | Değer |
|---|---|
| **Sürüm** | 1.3.0 |
| **Son doğrulama** | 2026-12-25 · 1.3.0: sayının anlamı, ana sayı sorusu ve olağan oynama web ve eklentide aynı sekiz dosyada bağımsız hesaplanmış sayılarla tutuyor (`html/test/anlam_esit.js`, `excel/test/ar/anlam.py`, LibreOffice); 280 üretilmiş dosyada sormadan yanlış ana sayı 131'den 4'e indi (`html/test/rastgele`); gerçek Excel'de denenmedi · önceki: 2026-12-24 · 1.2.0 gerçek Excel'de kuruldu ve dört örnek dosyayla denendi; bulunan iki hata (başlangıç saatinin ortalaması, yılbaşından beri ayı) düzeltildi · önceki: 2026-12-24 · Eklenti girintili adları, öğretim yılını, saat biçimli süreyi ve gösterge tablosunu tarayıcı gibi okuyor (`excel/test/ar/runduz.py`, LibreOffice) · önceki: 2026-12-24 · Web ve eklenti altı örnek dosyada aynı özet sayılarını veriyor (`html/test/esit_ozet.js`, `excel/test/ar/esit_ozet.py`); sürüm ve tarih Diğer menüsünde ve eklenti şeridinde; pano ana kartındaki sayı 1280 ve 390 pikselde tek satır · önceki: 2026-12-24 · DÜŞEYARA ile gelen tarih tarih görünür, yakın milyonlar iki ondalık |
| **Test** | `html/test` (Playwright) ve `excel/test/ar` (LibreOffice'te makro); hepsi CI'da |
| **Demo** | https://otopano.ysfdurak.com/ |
| **Yayın** | Cloudflare Workers (`node tools/yayin.mjs`); indirilebilir paket: Actions → Paket |
| **Bilinen sınır** | Tarayıcı sürümü ana sayıyı ancak kanıtı varsa yazar; yoksa özet kayıt sayısıyla açılır (98 gerçek dosyanın 58'inde). Emin ve yanlış 98 dosyada 2, görülmemiş 47 dosyada 3 (`html/test/acik_veri/OKU.md`). Kanıt kuralı eklentide de var (emin değilse sorar; 23 gerçek dosyada iki ürünün kararı aynı); yeni tarih biçimleri, yıl sütunu, uzak tarih ve iki sınama eklentide henüz yok. Paketteki `Otopano.xlam` kaynaktan üretilir ve üç bağımsız okuyucuyla geri okunur; gerçek Excel'de açılışı her sürümde elle denenir. Eklenti CI'da LibreOffice ile sınanır; şerit (sürüm yazısı dahil), grafik görünümü ve hız gerçek Excel'de elle denenir. 50 bin satırın üstünde tarayıcı sürümü önerilir. |
| **Sonraki adım** | Hazır `Otopano.xlam` (Excel olmadan üretilen) gerçek Excel'de açılıyor mu: `Kur.cmd` ile kur, şerit ve bir düğme çalışsın; olmadan 1.3.0 paketi yayımlanmaz. 1.3.0 eklentisini gerçek Excel'de dene: ana sayı sorusunun kutusu, kayıt defterine yazılan sütun kararı ve büyük dosyada süre (kullanıcının bilgisayarı gerekir). |

Commit bilgisi bilerek bu tabloda yok: belge kendi commit'ini yazamaz; doğrulanan commit, CI çalıştırmasının özetinde görünür.
