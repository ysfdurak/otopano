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
| Excel şeridi | 9 grup, 44 üst öğe | 6 grup, 26 üst öğe; **287 komutun hepsi duruyor** (testle denetlendi) |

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
- **Veriyi düzelt:** Eşleşme kontrolü · menüler: Temizleme, Karşılaştır, Ayıkla ve maskele
- **Formül ve araçlar:** menüler: Formül yaz (Arama, Mantık, Sayı ve istatistik, Metin, Tarih, Finans alt menüleri), Birleştir ve özetle, Denetim, Enflasyon ve bütçe, Sırayla ekle ve senaryo · Formülleri değere çevir
- **Küp ve arşiv:** filtre paneli, uygula ve güncelle, yılı arşivle, rapor, analiz, klasör, demo
- **Diğer araçlar:** az kullanılan pratik komutlar

## Kararlar ve nedenleri

- **Hiçbir özellik silinmedi, yalnız yerleri değişti.** İç bölüm adları (`fx`, `match`, `tools`...) korundu. Böylece senaryolar, eski bağlantılar ve testler kırılmadı.
- **Gruplar kod adıyla değil soruyla adlandırıldı.** "Metin: ek" ya da "Sayı: ek" gibi gruplar, kodun nereye eklendiğini anlatıyordu; kullanıcıya bir şey söylemiyordu.
- **Az kullanılan araçlar gizlenmedi.** "Diğer araçlar"da duruyorlar ve aramayla da bulunuyorlar (kullanıcının seçimi).
- **Şeritteki grup adı karşılaştırması dile dayanıklı.** Derleme bazı grup adlarını İngilizceye çeviriyor, bazılarını çevirmiyor. Şerit iki adı da aynı dile getirip karşılaştırıyor (`RibEq`). Bu yapılmazsa İngilizce Excel'de gruplar yanlış menüye düşüyor.
- **Şerit yalnız kurulumda yazılır.** `Otopano_Kur` yeni şeridi eklenti dosyasının içine koyar. Kod sonradan mevcut eklentiye içe aktarılırsa şerit eski kalır. Güncellerken boş kitapta `Otopano.bas` içe aktarılıp `Otopano_Kur` çalıştırılmalı (OKU-BENI, adım A).

## Testler

- `html/test/sade.js` 26 denetim yapar:
  - 5 üst sekme ve alt bölümler (TR/EN),
  - arama sonuçlarının doğru yere götürmesi (yinelenen → Karşılaştır, düşeyara → Formüller, enflasyon → Enflasyon ve bütçe),
  - Pano ayarları menüsü ve iç menülerin açık kalması,
  - 390 px'te taşma olmaması, konsol hatası olmaması.
- `excel/test/ar/serit_kontrol.py`: şerit XML'i TR ve EN'de üretilir. Komut sayısı ve kimlikleri iki dilde aynı olmalı. Eski şeritle karşılaştırması bir kez yapıldı: 287 = 287, fark yok.

## Sıradaki adımlar / burada bir test daha yapalım

- **Görevle gezme (5 dakika, sen):** Gerçek bir stok raporu aç, şu üç işi yardım metni okumadan dene:
  1. "Bu raporda tekrar eden ürün var mı?"
  2. "Fiyatı başka listeden getir"
  3. "Yöneticiye tek sayfa özet gönder"

  Takıldığın yeri yaz.
- **Özet sayfası** hâlâ uzun (telefonda yaklaşık 4.100 px). Ayrıntı tablolarının kapalı gelmesi düşünülebilir.
- **Enflasyon ve bütçe** ilk ekranında 15 açılır kutu var. "Kaynaklar ve ayarlar" başlığının ilk açılıştan sonra kapalı gelmesi daha iyi olur.
