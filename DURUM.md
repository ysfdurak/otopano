# Durum

Bu tablo projenin şu anki gerçek durumudur; ayrıntı `docs/PROJE.md`'dedir.
Her sürümde ya da doğrulamada güncellenir; `tools/durum-kontrol.mjs` CI'da tutarlılığını denetler (şablon: ysfdurak.com/sablonlar/durum).

| Alan | Değer |
|---|---|
| **Sürüm** | 1.2.0 |
| **Son doğrulama** | 2026-12-24 · 1.2.0 gerçek Excel'de kuruldu ve dört örnek dosyayla denendi; bulunan iki hata (başlangıç saatinin ortalaması, yılbaşından beri ayı) düzeltildi · önceki: 2026-12-24 · Eklenti girintili adları, öğretim yılını, saat biçimli süreyi ve gösterge tablosunu tarayıcı gibi okuyor (`excel/test/ar/runduz.py`, LibreOffice) · önceki: 2026-12-24 · Web ve eklenti altı örnek dosyada aynı özet sayılarını veriyor (`html/test/esit_ozet.js`, `excel/test/ar/esit_ozet.py`); sürüm ve tarih Diğer menüsünde ve eklenti şeridinde; pano ana kartındaki sayı 1280 ve 390 pikselde tek satır · önceki: 2026-12-24 · DÜŞEYARA ile gelen tarih tarih görünür, yakın milyonlar iki ondalık |
| **Test** | `html/test` (Playwright) ve `excel/test/ar` (LibreOffice'te makro); hepsi CI'da |
| **Demo** | https://otopano.ysfdurak.com/ |
| **Yayın** | Cloudflare Workers (`node tools/yayin.mjs`); indirilebilir paket: Actions → Paket |
| **Bilinen sınır** | Eklenti CI'da LibreOffice ile sınanır; şerit (sürüm yazısı dahil), grafik görünümü ve hız gerçek Excel'de elle denenir. 50 bin satırın üstünde tarayıcı sürümü önerilir. |
| **Sonraki adım** | 1.2.0 eklentisini gerçek Excel'de aç: "Diğer araçlar" grubunda "1.2.0 - 24.12.2026" yazısı görünmeli (kullanıcı). |

Commit bilgisi bilerek bu tabloda yok: belge kendi commit'ini yazamaz; doğrulanan commit, CI çalıştırmasının özetinde görünür.
