# Kurulum

## Tarayıcı sürümü (herkes için, kurulum yok)
`Otopano.html` dosyasına çift tıkla. İnternet, hesap ve yönetici yetkisi gerekmez; dosyan bilgisayarından çıkmaz.
Chrome, Edge ve Firefox'un güncel sürümlerinde çalışır.

**Kurumda dağıtım:** Dosyayı ortak klasöre ya da iç web sunucusuna koymak yeter; tek dosyadır, sunucu tarafı yoktur.
Sayfanın güvenlik politikası dışarıya bağlantıyı yasaklar (`connect-src 'none'`). BT denetimi için: tarayıcının geliştirici araçları > Ağ sekmesinde dosya açılınca hiçbir istek görünmez.

## Excel eklentisi (Windows)
Zip'i bir klasöre çıkar, Excel'i kapat, `Excel eklentisi/Kur.cmd` dosyasına çift tıkla; Excel'i açınca şeritte **Otopano** sekmesi görünür. Makro düzenleyicisi ve yönetici yetkisi gerekmez; Excel 2016 ve sonrası içindir. Kaldırmak için `Kaldir.cmd`.

`Kur.cmd` ne yapar: pakette hazır gelen `Otopano.xlam` dosyasını `%APPDATA%\Microsoft\AddIns` klasörüne kopyalar, internetten inen dosya işaretini kaldırır ve Excel açılışına kaydeder (`HKCU`, yalnız o kullanıcı). Başka hiçbir yere yazmaz.

**BT için:** `Otopano.xlam` Excel'de değil, kaynaktan üretilir (`excel/build_xlam.py`; içindeki kod pakette duran `Otopano.bas` ile bayt bayt aynıdır ve her sürümde otomatik denetlenir). Dosya imzalı değildir; makro politikası yalnız imzalı eklentiye izin veriyorsa kendi sertifikanızla imzalayın ya da tarayıcı sürümünü kullanın. Toplu dağıtım: `Kur.ps1 -Dosya <yol>` oturum açma betiğinden çağrılabilir.

Çift tıkla kurulum olmazsa (Excel 2010/2013, açılışta yükleme hatası): `OKU-BENI.txt` içindeki B yolu eklenti dosyasını Excel'in içinde üretir.
**Güncelleme:** Eklenti kendiliğinden güncellenmez ve internete bağlanmaz. Şeritte Otopano > Diğer araçlar altında sürüm numarası ve **Yeni sürüm var mı?** düğmesi durur; düğme yalnız [sürümler sayfasını](https://github.com/ysfdurak/otopano/releases) tarayıcıda açar.

Makro yasaksa eklenti gerekmez: tarayıcı sürümünde **Excel'e aktar**, aynı özeti canlı formüllerle `.xlsx` olarak indirir.

## Kurumunuzda kullanıyorsanız
Bir satır yazmanız yeter: iletisim@ysfdurak.com. Kişisel, okul ve şirket içi kullanım ücretsizdir ([LICENSE.md](LICENSE.md)).

---
**English.** Double-click `Otopano.html`; nothing to install, nothing leaves your computer. For IT: a single static file whose content security policy blocks all outgoing connections. The Excel add-in is optional: extract the zip, close Excel and double-click `Excel eklentisi/Kur.cmd` (no admin rights, Excel 2016 or later; details and a fallback in `OKU-BENI.txt`, English section at the end). It never goes online by itself; **Check for updates** on the ribbon only opens the releases page in the browser. If your organization uses it, a short note to contact@ysfdurak.com is appreciated.
