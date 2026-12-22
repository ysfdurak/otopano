# Otopano: proje dokümanı

Yaşayan belge. Son güncelleme: 22 Aralık 2026. Önceki kararlar: [KULLANICI_GOZUYLE.md](KULLANICI_GOZUYLE.md), küp arşivi: [ARSIV.md](ARSIV.md), Copilot karşılaştırması: [karsilastirma/KARSILASTIRMA.md](karsilastirma/KARSILASTIRMA.md).

## Ne işe yarar
Excel raporunu, sayılarının nereden geldiği belli olan tek sayfalık yönetici özetine çevirir. Tarayıcıda tek dosya (`dist/Otopano.html`), Excel'de eklenti (`dist/Otopano.bas`). İkisi aynı sonucu verir.

## İçeride ne oluyor
```
dosya / yapıştırma
  → okuma (data.js sheetRows)        saat, tarih, birleşik hücre
  → tablolara ayırma (denetim.js splitTables ↔ DnSplit) bir sayfada birden çok tablo, tekrar eden başlık
  → rapor biçimini düzeltme (tidy.js ↔ Otoduz.vba)
        iki satır başlık → boş tekrarlar → süreler → yan yana dönemler
  → temizleme (buildDataset)         toplam satırı, yazım farkı, aykırı satır
  → denetim (denetim.js ↔ Otodenet.vba) raporda yazan toplamlar satırlardan yeniden hesaplanır
  → roller (ozRoles ↔ OzRoles)       tarih, ölçü, plan, kırılım: önce değere, sonra ada bakar
  → özet (ozModelZaman/Stok/Liste)   kartlar, ne değişti, dikkat edilecekler
  → çıktı                            ekran, PDF, görsel, metin, formüllü Excel
```

## 22 Aralık 2026 değerlendirmesi: ne bulundu, ne değişti
Yöntem: programı bilmeyen biri gibi, insanların elindeki türden altı dosyayla denendi. Eski testlerin hepsi yeşildi; bulguların hiçbirini yakalamıyordu, çünkü örnek dosyaların hepsi düzgün listeydi.

| Bulgu | Önce | Sonra |
| --- | --- | --- |
| Birleştirilmiş hücre | İzmir'in üç vardiyasından yalnız biri sayılıyordu (7.210); uyarı yoktu | Metin alttaki satırlara da sayılır, bildirilir |
| Ayları yan yana rapor | "Nisan toplamı", "Mart / Toplam oranı" gibi anlamsız kartlar | "Eki 2026 için Satış 1,8 Mn, önceki aya göre −%8,7" |
| Yaş, puan, yüzde | Toplanıyordu ("Oran %1.182") | Ortalaması alınır |
| Metin sayılar (eklenti) | Özet sessizce 0 yazıyordu | Kopyada sayıya çevrilir |
| Eklentinin düzeltmeleri | Kullanıcının hücrelerine yazılıyordu | "(temiz)" adlı kopyaya yazılır |
| Dikkat listesi | Küçük tabanlı yüzdeler üstteydi (+%1.046) | Kendi geçmişiyle kıyas ve tutara göre sıra; asıl kaynak (MB-105, +97,4 bin) üstte |
| Biten projeler | "Bitiş geçti" diye listeleniyordu | Bitti / İptal sayılmaz |
| Pano ile Özet | Aynı sayı biri ▼, öteki ▲ | Panoda iki kıyas birden |
| Giriş | Ne üreteceği görünmüyordu | Önce/sonra örneği, üç iş, yapıştırma, üç örnek veri |

## 22 Aralık 2026, ikinci tur: ürünü ayıran şey
Piyasaya bakıldı: Copilot ve benzerleri temiz tablo ister, bulut araçları dosyayı sunucuya yükler. Boşluk iki yerdeydi: **raporu olduğu gibi okumak** ve **raporun doğruluğunu denetlemek**.

| Bulgu / eksik | Önce | Sonra |
| --- | --- | --- |
| TL ve USD aynı sütunda | Birlikte toplanıyordu, uyarı yoktu | En çok satırı olan para birimiyle açılır, düğmeyle değişir; süzgeç kalkarsa uyarır |
| Bir sayfada iki tablo | Tek tablo sanılıyordu, "Sorun bulunmadı" yazıyordu | Ayrılır, özetin üstünden geçilir |
| Her ay ayrı sayfada | Yalnız ilk sayfa seçiliydi | Hepsi seçili gelir, sayfa adı dönem olur |
| Anket | Yalnız kayıt sayısı | Soru soru ortalama |
| "Hafta 36", 1..31 | Her hafta ayrı kart | Dönem |
| Rapordaki toplamlar | Yalnız atlanıyordu | Denetlenir, nedeni yazılır |
| 300 bin satır | 10 sn | 4,5 sn (`fold` sonuçları bellekte tutulur) |

**Denetim neden güvenilir?** Yanlış alarm güveni bitirir. Bu yüzden: hiçbir sütun tutmuyorsa hüküm verilmez (toplamın neyi topladığı yanlış anlaşılmış olabilir), ortalama ya da en büyük değer yazılmış satır toplam sayılmaz, fark %50'yi aşarsa susulur. `html/test/denetim.js` 600 rastgele doğru raporda sıfır yanlış alarm, eklenen her hatada doğru satır ister. İlk gerçek bulgusu bizim kendi test dosyamızdı (`plan_fiili.xlsx`, ara toplamlar gerçekten yanlıştı).

**Neden uyarı yöneticinin çıktısına girmiyor?** Tutmayan toplam, raporu hazırlayanın düzelteceği bir iştir. Hepsi tutuyorsa kopyalanan metne "karşılaştırıldı, tutuyor" yazılır.

## Kararlar ve nedenleri
- **Rapor biçimi kuralları iki dilde ayrı yazılır (JS ve VBA).** Ortak çekirdek mümkün değil: eklenti internetsiz, kurulumsuz VBA. Bedeli: kural değişince iki dosya birlikte değişir. Korunması: aynı altı dosya iki tarafta da denenir (`html/test/rapor.js`, `excel/test/ar/runduz.py`); beklenen sayılar programdan bağımsız hesaplanır (`rapor_beklenen.py`).
- **Birleşik hücrede sayı yayılmaz, yalnız metin yayılır.** Sayı yayılsaydı toplam katlanırdı.
- **Boş bırakılan tekrar, ancak sütunun en az %45'i boşsa ve her değer bir kez geçiyorsa doldurulur.** Yoksa eksik ürün kodlarına yanlış kod yazılırdı.
- **Raporda olmayan ay sıfır sayılmaz.** Yan yana tabloda yazmayan ay yoktur; işlem listesinde kaydı olmayan ay ise sıfırdır.
- **Satır toplamı sütunu alınmaz.** Her aya tekrar yazılır ve toplam katlanır.

## Bilinen sınırlar
- Eklenti LibreOffice'te sınandı; bu sürüm gerçek Excel'de henüz denenmedi. "Tüm grafikler" düzeltmesi de öyle.
- Saat biçimli süreler yalnız tarayıcıda dakikaya çevrilir.
- "(düz)" sayfası o anki verinin fotoğrafıdır: rapor sayfası değişince komut yeniden çalıştırılır.
- Denetim, süzülmüş ya da gizlenmiş satırları dışarıda bırakan ALTTOPLAM formülünü ayırt edemez; o durumda "tutmuyor" diyebilir.
- Eklentide bir sayfadaki tablolardan yalnız seçili hücrenin bulunduğu özetlenir.
- Eklenti dosyası (.xlam) ilk kez Excel içinde üretilir; hazır .xlam gerçek Excel denemesinden sonra pakete girer.

## Burada bir test daha yapalım
Gerçek Excel'de beş dakika: ayları yan yana duran bir raporda **Otomatik tasarla**; "(düz)" sayfası, özet ve senin sayfanın değişmediği. Sonra aynı dosyada **Tüm grafikler** süresi.

## Mülakat soruları
- **Bütün testler yeşilken program nasıl yanlış sayı verebiliyordu?** Testler programın beklediği düzgün listelerle yazılmıştı. Birleşik hücreli raporda iki vardiya sessizce gruptan düştü. Sonra beklenen sayıyı programdan bağımsız hesaplayan ve gerçek rapor biçimlerini deneyen testler eklendi.
- **Neden yüzdeye göre değil tutara göre sıralıyorsun?** Yüzde küçük tabanda büyür: 1.000'den 11.000'e çıkan grup, 14 binden 111 bine çıkanın önüne geçiyordu.
- **İki ürünün aynı kaldığını nasıl biliyorsun?** Aynı dosyalar, aynı bağımsız doğru cevaplar; ayrıca uzun ve yan yana biçimin aynı özeti verdiği rastgele tablolarla denenir (`hoyrat.js`).
