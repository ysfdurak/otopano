# Copilot (copilot.microsoft.com, ücretsiz, dosya yükleyerek) — 3 Aralık 2026
## S1 Ekim 2026 cirosu ve geçen yılın aynı ayına göre
Cevap: Ekim 2026 307.252,73 TL; Ekim 2025 255.886,05 TL; +%20,07. Hesap formülü gösterildi, her satırda kaynak simgesi.
Puan: DOĞRU (tam). Not: toplam satırı ve aykırı satır bu ayı etkilemiyor.
## S2 Değişimin en büyük kaynağı (bölge ve kategori)
Cevap: Bölge ve kategori ayrı tablolar. Marmara +29.614,84; Ege +26.593,47; İç Anadolu +4.865,83; Akdeniz -9.707,46. Mobilya +56.112,67; Tekstil +10.896,73; Mutfak -1.777,56; Aydınlatma -13.865,16. Sonuç: Marmara ve Mobilya.
Puan: DOĞRU (tüm sayılar temiz veriyle aynı, pandas ile kontrol). Kesişimi (Marmara·Mobilya +24.529, Ege·Mobilya +24.434 hemen arkada) ayrıca hesaplamadı; sonuç yine doğru yere işaret ediyor. Otopano tarayıcı ürün kodu (MB-105) dedi; eklenti Marmara·Mobilya dedi. Bu soruda Copilot yöneticiye daha uygun cevap verdi.
## S3 Ocak-Ekim 2026 vs 2025
Cevap: 2025 2.994.859,00; 2026 5.852.072,39; +%95,40. Uyarı yok.
Puan: YANLIŞ. Aykırı satırı (2.538.974, virgül kayması) fark etmeden toplama kattı. Dosyadan bulunabilecek en iyi cevap +%10,5 (yinelenenler de çıkınca), temiz veride +%11,4. Otopano düzeltmeden önce aynı +%95,4'ü veriyordu ama uyarıyordu; şimdi +%10,6 ve not. 2025 toplamı doğru (yinelenenler dahil).
## S4 Veri kalitesi sorunları
Cevap: 6 yinelenen çift (tarih, mağaza, tutarlarıyla, hepsi doğru); Genel Toplam satırı (9.276 adet, 9.356.522,08); bölge yazımları (İç Anadolu, "İç Anadolu ", iç anadolu, Ic Anadolu); ürün kodlarında 12 farklı küçük harf/sonda boşluk yazımı (hepsi doğru); Ä°stanbul KadÄ±köy bozuk karakter; aykırı 2026-04-08 Ege Manisa Mobilya MB-104 2.538.974 TL ve bunun %95,4'ü şişirdiğini kendisi söyledi; temizleyip yeniden hesaplamayı teklif etti.
Puan: TAM. Hepsi pandas ile doğrulandı. Not: veride "IÇ ANADOLU" yazımı hiç yok (üretici o satırlara denk getirmedi); KARSILASTIRMA.md'deki "dört farklı biçim" ifadesi yanlıştı: 3 farklı yazım + doğru yazım = 4.
Ders: Copilot sorunları sorulunca buluyor ama hesaplarken kendiliğinden kontrol etmiyor (S3).
## S5 Kaç farklı bölge
Cevap: Ham 8 değer (Genel Toplam dahil, listesi doğru), temizlenince 4.
Puan: TAM. Not: önceki soruda (S4) sorunları konuştuğu için bağlam yardım etmiş olabilir; ilk soru olarak sorulsa aynı cevabı vermesi garanti değil.
## S6 Ürün Kodu eşleştirme
Cevap: 12 farklı yazım; 6 sonda boşluk (AY-101, MB-101, MT-102, TX-101, TX-102, TX-104), 6 küçük harf (ay-102, ay-105, mb-101, tx-103, tx-104, tx-105); hepsi listedeki koda karşılık geliyor; tanımsız kod yok.
Puan: DOĞRU, küçük eksiklerle: (1) Satır sayısını vermedi (14 satır: 6 boşluk, 8 küçük harf); düzeltilecek satırlar listelenmedi. (2) Excel bağlamı: DÜŞEYARA büyük/küçük harfe bakmadığı için küçük harfliler Excel'de eşleşir; #YOK veren yalnız 6 sonda-boşluk satırı. Copilot bunu ayırmadı ("tam eşleşme" diye hepsini aynı kefeye koydu). Otopano tarayıcı bu testte "hepsi eşleşiyor" demişti (kodlar okurken temizlendiği için) — burada Copilot daha bilgilendirici.
