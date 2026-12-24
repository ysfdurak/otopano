# Kurulum

## Tarayıcı sürümü (herkes için, kurulum yok)
`Otopano.html` dosyasına çift tıkla. İnternet, hesap ve yönetici yetkisi gerekmez; dosyan bilgisayarından çıkmaz.
Chrome, Edge ve Firefox'un güncel sürümlerinde çalışır.

**Kurumda dağıtım:** Dosyayı ortak klasöre ya da iç web sunucusuna koymak yeter; tek dosyadır, sunucu tarafı yoktur.
Sayfanın güvenlik politikası dışarıya bağlantıyı yasaklar (`connect-src 'none'`). BT denetimi için: tarayıcının geliştirici araçları > Ağ sekmesinde dosya açılınca hiçbir istek görünmez.

## Excel eklentisi (Windows)
Adımlar: `Excel eklentisi/OKU-BENI.txt` (depoda `excel/kurulum/OKU-BENI.txt`). İlk kurulumda eklenti dosyası (`Otopano.xlam`) Excel içinde bir kez üretilir; öteki bilgisayarlara `Kur.cmd` ile dağıtılır. Yönetici yetkisi gerekmez.
**Güncelleme:** Eklenti kendiliğinden güncellenmez ve internete bağlanmaz. Şeritte Otopano > Diğer araçlar altında sürüm numarası ve **Yeni sürüm var mı?** düğmesi durur; düğme yalnız [sürümler sayfasını](https://github.com/ysfdurak/otopano/releases) tarayıcıda açar.

Makro yasaksa eklenti gerekmez: tarayıcı sürümünde **Excel'e aktar**, aynı özeti canlı formüllerle `.xlsx` olarak indirir.

## Kurumunuzda kullanıyorsanız
Bir satır yazmanız yeter: iletisim@ysfdurak.com. Kişisel, okul ve şirket içi kullanım ücretsizdir ([LICENSE.md](LICENSE.md)).

---
**English.** Double-click `Otopano.html`; nothing to install, nothing leaves your computer. For IT: a single static file whose content security policy blocks all outgoing connections. The Excel add-in is optional; see `OKU-BENI.txt` (English section at the end). It never goes online by itself; **Check for updates** on the ribbon only opens the releases page in the browser. If your organization uses it, a short note to contact@ysfdurak.com is appreciated.
