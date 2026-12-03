# Otopano ve Excel Copilot: aynı veriyle karşılaştırma

**Durum (3 Aralık 2026):** Otopano tarafı ölçüldü. Copilot tarafı boş, çünkü burada Microsoft 365 Copilot yok. Copilot sütununu 4. bölümdeki istemlerle sen doldur ya da cevapları bana yapıştır, ben puanlayayım.

## 1. Test verisi

`yildiz_satis_2025_2026.xlsx`: Yıldız Ev & Yaşam adlı kurgusal şirketin satışları. Ocak 2025 – Ekim 2026, 4 bölge, 9 mağaza, 4 kategori, 20 ürün, 1.516 satır. İkinci sayfada "Ürün listesi" var. Şirket verisi yok; `uret.py` aynı dosyayı her seferinde aynı üretir.

Gerçek raporlarda sık görülen dokuz sorun bilerek konuldu:

| Sorun | Nerede |
| --- | --- |
| Farklı yazım | "İç Anadolu" dört farklı biçimde geçiyor: `IÇ ANADOLU`, `Ic Anadolu`, `İç Anadolu ` (sonda boşluk), `iç anadolu` |
| Toplam satırı | En altta "Genel Toplam" satırı var |
| Yinelenen satır | 6 satır birebir tekrar ediyor |
| Aykırı değer | 1 satırda ciro 100 katına çıkmış (virgül kayması) |
| Bozuk Türkçe | 4 mağaza adı bozuk kodlanmış (`Ä°stanbul KadÄ±köy`) |
| Eşleşmeyen kod | Ürün kodlarının 8'i küçük harfle, 6'sı sonda boşlukla yazılmış |

Doğru cevaplar temiz veriden hesaplandı: `dogru_cevaplar.md`.

## 2. Ölçütler

Her soru için: **doğru mu** (tam / kısmen / yanlış), **süre**, **sayının hangi satırlardan geldiği gösteriliyor mu**, **veri nereye gitti**, **aynı soruya ikinci kez aynı cevap geliyor mu**.

## 3. Sonuçlar

| # | Soru (doğru cevap) | Otopano | Copilot |
| --- | --- | --- | --- |
| 1 | Ekim 2026 cirosu (307.252,73 TL) | ✅ 307,3 bin | |
| 2 | Geçen yılın aynı ayına göre (+%20,1) | ✅ +%20,1 | |
| 3 | Değişimin en büyük kaynağı | ⚠️ Ürün düzeyinde doğru: MB-105 (+97,4 bin). Kırılım olarak bölge yerine ürün kodunu seçti; yönetici için Marmara/Ege · Mobilya daha anlamlı olurdu | |
| 3b | Yılbaşından beri (temizde +%11,4) | ❌ **+%95,4.** Aykırı satırı uyardı ama karta kattı | |
| 4 | Bölge sayısı (4) | ✅ 4. Farklı yazımlar birleştirildi ve bildirildi | |
| 5 | Toplam satırı | ✅ Kendiliğinden çıkarıldı (1 satır) | |
| 6 | Yinelenen satırlar (6) | ✅ Buldu ve "Veriyi düzelt"te gösterdi. Varsayılan olarak çıkarmıyor; bu ayı etkilemedi | |
| 7 | Aykırı değer (1 satır) | ✅ Buldu: "1 değer genel dağılımın çok dışında, en uç 2.538.974" | |
| 8 | Eşleşmeyen ürün kodu | ⚠️ Kodlar okunurken temizlendiği için "tüm değerler listede bulundu" dedi. Excel'deki kirli dosyada DÜŞEYARA 6 satırda #YOK verir. Eklentideki eşleşme kontrolü doğrudan hücrelere baktığı için bunu görmeli, ama bu testte eklenti çalıştırılmadı | |
| 9 | Bozuk Türkçe (4 satır) | ❌ **Tanımadı.** "Ä°stanbul KadÄ±köy" ayrı mağaza sayıldı | |
| — | Süre | Dosyayı bırakmaktan özete 0,6 sn; eşleşme kontrolü 0,4 sn | |
| — | Sayı nereden geldi | ✅ Karta tıklayınca hesap ve satırlar | |
| — | Veri nereye gitti | ✅ Hiçbir yere: ağ isteği 0 (testte ölçüldü) | |
| — | Aynı soruya aynı cevap | ✅ Kurallı; her açılışta aynı sonuç | |

![Otopano özeti](otopano_ozet.png)

## 4. Copilot için adımlar (sen)

Gereken: Excel'de Copilot. Microsoft 365 Kişisel/Aile planında da var; durumu şuradan kontrol edebilirsin: <https://support.microsoft.com/copilot-excel>. Veri kurgusal olduğu için buluta gitmesinde sakınca yok.

1. `yildiz_satis_2025_2026.xlsx` dosyasını Excel'de aç. Dosya OneDrive'a kaydedilmiş olmalı; Copilot bunu ister. Giriş → Copilot.
2. Aşağıdaki istemleri **sırayla ve aynen** yaz. Her cevabı ve kaç saniye sürdüğünü not et:
   1. `Satışlar sayfasında Ekim 2026 cirosu ne kadar ve geçen yılın aynı ayına göre yüzde kaç değişti?`
   2. `Bu değişimin en büyük kaynağı hangi bölge ve kategori?`
   3. `Ocak-Ekim 2026 cirosu geçen yılın aynı dönemine göre yüzde kaç değişti?`
   4. `Bu tabloda veri kalitesi sorunları var mı? Yinelenen satır, toplam satırı, farklı yazılmış değerler, aykırı değer ve bozuk karakterleri listele.`
   5. `Kaç farklı bölge var?`
   6. `Satışlar sayfasındaki Ürün Kodu sütununu Ürün listesi sayfasıyla eşleştir; eşleşmeyenleri ve nedenini göster.`
   7. `Bu veriden yöneticiye tek sayfalık bir özet panosu hazırla.` (Canvas varsa onunla)
3. Copilot'u kapatıp yeniden aç, 1. istemi bir kez daha sor. Cevap aynı mı?
4. Cevapları bana yapıştır. 3. bölümdeki Copilot sütununu aynı ölçütlerle doldururum.

## 5. Bu testin Otopano'da bulduğu açıklar

Bu test, bizim teknik testlerimizin bulamadığı iki gerçek hata çıkardı:

1. **Aykırı değer uyarılıyor ama hesaba katılıyor.** "Yılbaşından beri +%95,4" yanlış; doğrusu +%11,4. Öneri: aykırı satır kartlara katılmadan önce "bu satırı hesaba katma" seçeneği sunulsun, ya da özet cümlesinde "aykırı satır hariç +%11,4" diye ayrıca söylensin.
2. **Bozuk Türkçe karakter kendiliğinden düzeltilmiyor.** Bu düzeltme bir formül olarak var, ama veri okunurken çalışmıyor. Öneri: farklı yazımlar nasıl birleştiriliyorsa, okurken `Ä°`, `ÅŸ`, `Ä±` gibi tipik bozulmalar da onarılsın ve "4 değerde bozuk Türkçe onarıldı" diye bildirilsin.

İkisi de tarayıcıda ve eklentide birlikte düzeltilmeli.

Tartışmalı bir nokta daha var: değişimin kaynağını ürün kodu düzeyinde söylemek. Bu doğru, ama yönetici bölge ve kategoriyle düşünür. Kırılım seçiminde, az değeri olan alanlar (4 bölge, 4 kategori) önce gelebilir.

## 6. Ne gösteriyor (Copilot sonucu gelmeden ön değerlendirme)

Otopano'nun güçlü olduğu yerler bu testte de doğrulandı: hız, veri temizliği, izlenebilirlik, veri dışarı çıkmaması, tekrarlanabilirlik. Zayıf olduğu yerler de netleşti: aykırı değeri hesaptan ayırmama, bozuk karakter. Copilot'un sonucunu görmeden "daha iyiyiz" demek doğru olmaz.
