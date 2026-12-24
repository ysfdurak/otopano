# Otokat.vba icin kisa kaliplari uretir: komut sarmalayicilari ve il koordinatlari
import pathlib,sys
SCR=sys.argv[1]
K2=[('stackC','Yığılmış sütun','Sütun ve çubuk','xx2','P',52,1),('stack100C','%100 yığılmış sütun','Sütun ve çubuk','xx2','P',53,1),('stackB','Yığılmış çubuk','Sütun ve çubuk','xx2','P',58,0),('stack100B','%100 yığılmış çubuk','Sütun ve çubuk','xx2','P',59,0),('cluster','Kümelenmiş sütun','Sütun ve çubuk','xx2','P',51,1),('column','Sütun','Sütun ve çubuk','x','P',51,0),('rank','İlk 10 sıralaması','Sütun ve çubuk','x','P',57,0),('lollipop','Lolipop','Sütun ve çubuk','x','T',0,0),
('lineMark','İşaretli çizgi','Çizgi ve alan','d','P',65,1),('area','Alan','Çizgi ve alan','d','P',1,1),('cumul','Kümülatif','Çizgi ve alan','d','T',0,1),('moving','Hareketli ortalama','Çizgi ve alan','d','T',0,1),('yoy','Yıllara göre aylık kıyas','Çizgi ve alan','d','T',0,1),('lineStack','Yığılmış alan','Çizgi ve alan','dx2','P',76,1),('area100','%100 yığılmış alan','Çizgi ve alan','dx2','P',77,1),('multiLine','Çok seri çizgi','Çizgi ve alan','dx2','P',4,1),
('pie','Pasta','Pay ve parça','x','P',5,0),('donut','Halka','Pay ve parça','x','P',-4120,0),('treemap','Ağaç haritası','Pay ve parça','x','T',0,1),('sunburst','Güneş patlaması','Pay ve parça','xx2','T',0,0),('funnel','Huni','Pay ve parça','x','T',0,0),('pareto','Pareto','Pay ve parça','x','T',0,1),('waterfall','Şelale','Pay ve parça','x','T',0,1),
('scatterL','Çizgili dağılım','İlişki','num2','T',0,0),('bubble','Kabarcık','İlişki','xnum2','T',0,0),('radar','Radar','İlişki','x','P',-4151,0),('radarFill','Dolgulu radar','İlişki','x','P',82,0),('box','Kutu','İlişki','xnum','T',0,1),
('combo','Birleşik sütun ve çizgi','Hedef ve kıyas','dnum2','T',0,1),('bullet','Hedef çizgili çubuk','Hedef ve kıyas','xnum2','T',0,0),('gauge','Gösterge','Hedef ve kıyas','num2g','T',0,0),('dumbbell','Halter (iki ölçü farkı)','Hedef ve kıyas','xnum2','T',0,0),('variance','Fark sütunu','Hedef ve kıyas','xnum2','T',0,1),('slope','Eğim (ilk ve son yıl)','Hedef ve kıyas','xd','T',0,0),
('calendar','Takvim ısı haritası','Tablo','d','T',0,1),('sparkT','Küçük çizgili tablo','Tablo','xd','T',0,1),
('kpiBig','KPI kartı','KPI','y','T',0,0),('kpiDelta','KPI ve değişim','KPI','y','T',0,0),('kpiSpark','KPI ve küçük çizgi','KPI','y','T',0,0),('kpiTarget','KPI ve hedef','KPI','num2g','T',0,0),('kpiProg','İlerleme çubuğu','KPI','num2g','T',0,0),('kpiTop','En yüksek kartı','KPI','x','T',0,0),('kpiLow','En düşük kartı','KPI','x','T',0,0),('kpiStrip','KPI şeridi','KPI','y','T',0,0),
('mapBub','İl kabarcık haritası','Harita','il','T',0,1)]
BASE=[('line','Çizgi'),('bar','Çubuk'),('share','Pay'),('heat','Isı tablosu'),('hist','Histogram'),('scatter','Dağılım')]
DASH=[('genel','Genel özet'),('yonetim','Yönetim panosu'),('satis','Satış panosu'),('finans','Finans panosu'),('operasyon','Operasyon panosu'),('ik','İnsan kaynakları panosu'),('stok','Stok panosu'),('bolge','Bölge panosu')]
REP=[('yonetim','Yönetim özeti'),('aylik','Aylık performans'),('donem','Dönem karşılaştırma'),('enler','En iyi ve en kötü'),('kirilim','Kırılım raporu'),('ozet','Özet tablo'),('hedef','Hedef ve gerçekleşen'),('kalite','Veri kalitesi')]
AUD=[('X_DisBaglanti','Dış bağlantıları listele'),('X_BaglantiKir','Dış bağlantıları kır'),('X_GizliSatirSutun','Gizli satır ve sütunları listele'),('X_GizliSayfaListe','Gizli sayfaları listele'),('X_BirlesikSec','Birleştirilmiş hücreleri seç'),('X_GomuluSabit','İçinde sabit sayı olan formüller'),('X_AdListesi','Adlandırılmış aralıklar ve bozuklar'),('X_DogrulamaIhlal','Doğrulama kuralına uymayanlar'),('X_Dongusel','Döngüsel başvuruları bul'),('X_OncuIz','Öncülleri izle'),('X_ArdilIz','Ardılları izle'),('X_IzTemizle','İz oklarını temizle'),('X_FormulGoster','Formülleri göster veya gizle'),('X_EnUzun','En uzun formüller'),('X_Volatile','Her hesapta yenilenen formüller'),('X_HataOzeti','Hata türü özeti')]
PRA=[('X_QrKod','QR kod ekle'),('X_Barkod','Barkod ekle (Code 128)'),('X_RenkSec','Renk seçici: rengi uygula veya kodunu al'),('X_OnayKutusu','Onay kutusu ekle'),('X_Icindekiler','Sayfa içindekiler listesi'),('X_AcilirListe','Açılır liste ekle')]
K2+=[('dot','Nokta','Sütun ve çubuk','x','T',0,0),('butterfly','Çift yönlü çubuk','Sütun ve çubuk','xnum2','T',0,0),('varwidth','Değişken genişlikli sütun','Sütun ve çubuk','xnum2','T',0,1),
('marimekko','Marimekko','Pay ve parça','xx2','T',0,1),('spectrum','Durum spektrumu','Pay ve parça','x','T',0,1),
('density','Yoğunluk eğrisi','İlişki','yraw','T',0,1),('ecdf','Kümülatif dağılım','İlişki','yraw','T',0,0),('regScatter','Eğilim çizgili dağılım','İlişki','num2','T',0,0),('corr','Korelasyon matrisi','İlişki','nums','T',0,1),
('gantt','Gantt','Proje ve süreç','xdd','T',0,1),('milestone','Kilometre taşı yol haritası','Proje ve süreç','xd','T',0,1),('bottleneck','Süreç ve darboğaz','Proje ve süreç','xnum','T',0,0),
('ring','İlerleme halkası','Hedef ve kıyas','num2g','T',0,0),('thermo','Termometre','Hedef ve kıyas','num2g','T',0,0),('targetActual','Hedef ve gerçekleşen','Hedef ve kıyas','xnum2','T',0,0),('deltaWf','Fark şelalesi','Hedef ve kıyas','xnum2','T',0,1),('arrow','Önce ve sonra oku','Hedef ve kıyas','xnum2','T',0,1),
('stepDelta','Kademeli fark','Çizgi ve alan','d','T',0,1),('forecast','Tahmin konisi','Çizgi ve alan','d','T',0,1),('control','Kontrol grafiği','Çizgi ve alan','d','T',0,1),('roll12','12 dönem kayan toplam','Çizgi ve alan','d','T',0,1),('bump','Sıralama değişimi','Çizgi ve alan','dx2','T',0,1),('smallMult','Küçük çoklu grafikler','Çizgi ve alan','dx2','T',0,1),
('season','Mevsimsellik tablosu','Tablo','d','T',0,1),
('genCard','Cinsiyet oran kartı','İnsan kaynakları','gen','T',0,0),('genPicto','Piktogram cinsiyet','İnsan kaynakları','gen','T',0,0),('genAge','Cinsiyet ve yaş','İnsan kaynakları','gennum','T',0,0),
('kpiRing','Halka ilerleme kartı','KPI','num2g','T',0,0),('kpiSeg','Bölümlü hedef','KPI','num2g','T',0,0),('kpiDuo','İkili karşılaştırma','KPI','num2g','T',0,0),('kpiBars','KPI ve mini sütunlar','KPI','y','T',0,0),('kpiBelow','Değer altı mini sütunlar','KPI','y','T',0,0),('kpiArea','Alan trendi kartı','KPI','y','T',0,0),('kpiGauge','Gauge hedefi kartı','KPI','num2g','T',0,0)]
for _i,_l in [('mapTR','Türkiye il ve bölge haritası'),('world','Dünya haritası'),('mapEU','Avrupa haritası'),('mapUS','ABD haritası'),('mapDE','Almanya haritası'),('mapFR','Fransa haritası'),('mapGB','Birleşik Krallık haritası'),('mapCA','Kanada haritası'),('mapAU','Avustralya haritası'),('mapBR','Brezilya haritası'),('mapIN','Hindistan haritası'),('mapMX','Meksika haritası'),('mapES','İspanya haritası'),('mapIT','İtalya haritası'),('mapJP','Japonya haritası')]:
    K2.append((_i,_l,'Harita','gmap','T',0,1))
DASH+=[('pazarlama','Pazarlama panosu'),('musteri','Müşteri panosu'),('uretim','Üretim panosu'),('proje','Proje panosu'),('satinalma','Satın alma panosu')]
REP+=[('satis','Satış raporu'),('finans','Finans raporu'),('ik','İnsan kaynakları raporu'),('stok','Stok raporu'),('projerap','Proje raporu'),('genelrap','Genel rapor')]
AUDV=[('X_VFormul','Formülleri vurgula'),('X_VHata','Hatalı hücreleri vurgula'),('X_VDisBaglanti','Dış bağlantılı formülleri vurgula'),('X_VSabit','Sabit değerleri vurgula'),('X_VBos','Boş hücreleri vurgula'),('X_VTutarsiz','Tutarsız formülleri vurgula'),('X_VDogrulama','Doğrulamalı hücreleri vurgula'),('X_VKosullu','Koşullu biçimli hücreleri vurgula'),('X_VKilitli','Kilitli hücreleri vurgula'),('X_VKilitsiz','Kilitsiz hücreleri vurgula'),('X_VHataSatir','Hatalı satırları vurgula'),('X_VTemizle','Vurguları temizle')]
AUDL=[('X_FormulHaritasi','Formül haritası özeti'),('X_GorunurSec','Görünür hücreleri seç'),('X_FormulMetin','Formülleri metin olarak çıkar'),('X_KopruListe','Köprüleri listele'),('X_YorumListe','Yorum ve notları listele'),('X_SayfaListe','Sayfaları listele'),('X_KorumaOzeti','Sayfa koruma özeti')]
QUICK=[('X_KomutAra','Ne yapmak istiyorsun? (komut ara)'),('X_YoneticiOzeti','Yönetici özeti (veriye göre otomatik)'),('X_SablondanKur','Şablondan kur (hazır dashboard şablonu)'),('X_ToplamDenetle','Rapordaki toplamları denetle (tutuyor mu)'),('X_OzetPdf','Özet: tek sayfa PDF olarak kaydet'),('X_OzetSatirlar','Özet: sayının dayandığı satırları göster'),('Otoformul_Liste','Bütün komutlar'),('X_GeriAl','Son işlemi geri al'),('X_OtoSigdir','Otomatik sığdır')]
CLEAN=[('X_TabloBicim','Hızlı tablo biçimlendir'),('X_BosDoldur','Boşlukları doldur'),('X_DesenBul','Desenle bul'),('X_HucreTekrar','Hücrede tekrarları kaldır'),('F_CumleDuzeni','Cümle düzeni'),('F_BasaSona','Başa veya sona ekle'),('X_BenzersizVurgula','Benzersizleri vurgula')]
DATE2=[('X_TarihSec','Tarih seçici (takvimden seç)'),('F_TarihKontrol','Tarih kontrolü'),('X_TarihHiyerarsi','Tarih hiyerarşisi oluştur'),('F_YilCeyrek','Yıl ve çeyrek etiketi'),('F_AyBasi','Ay başı')]
MERGE=[('X_SayfalarBirlestir','Sayfaları alt alta birleştir'),('X_TablolarBirlestir','Seçili tabloları alt alta birleştir'),('X_CokluArama','Çoklu arama'),('X_GrupOzet','Grupla ve özetle')]
STAT=[('F_HareketliOrt','Hareketli ortalama'),('F_OncekiFark','Önceki satırdan fark'),('F_ZPuani','Z puanı'),('F_Aykiri','Aykırı değer (3 standart sapma)'),('F_Olcekle','0 ile 1 arasına ölçekle'),('F_YuzdelikSira','Yüzdelik sıra'),('F_EnBuyugeOran','En büyüğe oran'),('F_Oran','Oran veya marj (A / B)'),('F_Iceriyor','Metin içeriyor mu'),('F_AralikGrubu','Aralık grubu')]
GRP=[('F_GrupPay','Grup içindeki pay'),('F_GrupSira','Grup içindeki sıra'),('F_GrupBirikimli','Grup içinde birikimli'),('F_GrupSay','Gruptaki kayıt sayısı')]
PRA.append(('X_ResimliDogrulama','Resimli doğrulama'))
VER=[('X_FormulPaketi','Formül paketini bu kitaba ekle (=OTO.)'),('X_FormulDosyasi','Makrosuz formül dosyası oluştur'),('X_EskiExcelDenetimi','Eski Excel uyumluluk denetimi'),('X_ExcelSurumu','Excel sürümü ve eski Excel modu')]
out=["' ÜRETİLDİ: gen_kat.py. Elle değiştirme.",'']
out+=['Public Function K2Catalog() As Variant','    Dim s As String']
for t in K2: out.append('    s = s & "%s|%s|%s|%s|%s|%d|%d" & vbLf'%t)
out+=['    K2Catalog = Split(Left$(s, Len(s) - 1), vbLf)','End Function','']
for t in K2: out+=['Public Sub K_%s()'%t[0],'    K2Run "%s"'%t[0],'End Sub']
for t in BASE: out+=['Public Sub K_%s()'%t[0],'    K2RunBase "%s"'%t[0],'End Sub']
for t in DASH: out+=['Public Sub D_%s()'%t[0],'    K2Sablon "%s"'%t[0],'End Sub']
for t in REP: out+=['Public Sub R_%s()'%t[0],'    K2Rapor "%s", "%s"'%(t[0],t[1]),'End Sub']
out.append('')
groups=[]
cmds=[('K_'+t[0],t[1]) for t in BASE]
groups.append(('Temel grafikler',0,len(BASE)-1))
for g in ['Sütun ve çubuk','Çizgi ve alan','Pay ve parça','İlişki','Hedef ve kıyas','Proje ve süreç','Tablo','İnsan kaynakları','KPI','Harita']:
    a=len(cmds);cmds+=[('K_'+t[0],t[1]) for t in K2 if t[2]==g];groups.append((g,a,len(cmds)-1))
a=len(cmds);cmds+=[('D_'+t[0],t[1]) for t in DASH];groups.append(('Dashboard şablonları',a,len(cmds)-1))
a=len(cmds);cmds+=[('R_'+t[0],t[1]) for t in REP];groups.append(('Raporlar',a,len(cmds)-1))
a=len(cmds);cmds+=AUD;groups.append(('Formül denetimi: ek',a,len(cmds)-1))
a=len(cmds);cmds+=PRA;groups.append(('Pratik: ek',a,len(cmds)-1))
for _n,_l in [('Formül denetimi: vurgula',AUDV),('Formül denetimi: liste',AUDL),('Hızlı',QUICK),('Temizle ve ayıkla: ek',CLEAN),('Tarih: araçlar',DATE2),('Birleştir ve özetle',MERGE),('İstatistik ve sütun hesabı',STAT),('Grup hesabı',GRP),('Formül paketi ve Excel sürümü',VER)]:
    a=len(cmds);cmds+=_l;groups.append((_n,a,len(cmds)-1))
out+=['Private Function KatalogCommands() As Variant','    Dim s As String']
for c in cmds: out.append('    s = s & "%s|%s" & vbLf'%c)
out+=['    KatalogCommands = Split(Left$(s, Len(s) - 1), vbLf)','End Function','','Private Function KatalogGroups() As Variant','    Dim b As Long, s As String','    b = UBound(BaseCommands()) + UBound(ExtraCommands()) + 2']
for g,a,z in groups: out.append('    s = s & "%s|" & (b + %d) & "|" & (b + %d) & vbLf'%(g,a,z))
out+=['    KatalogGroups = Split(Left$(s, Len(s) - 1), vbLf)','End Function','']
import json
_md=json.load(open(pathlib.Path(__file__).resolve().parent.parent/'html/src/mapdata.json',encoding='utf-8'))
out+=['Public Function MapData(ByVal id As String) As String','    Select Case id']
for m in _md: out.append('        Case "%s": MapData = MapData_%s()'%(m['id'],m['id']))
out+=['    End Select','End Function','']
for m in _md:
    d='%d|%d\n%s'%(m['w'],m['h'],m['data'])
    out+=['Private Function MapData_%s() As String'%m['id'],'    Dim s As String']
    for ln in d.split('\n'):
        for i in range(0,len(ln),900):
            out.append('    s = s & "%s"'%ln[i:i+900])
        out.append('    s = s & vbLf')
    out+=['    MapData_%s = Left$(s, Len(s) - 1)'%m['id'],'End Function','']
_reg=json.load(open(SCR+'/ilreg.json',encoding='utf-8'))
_rs=';'.join(k+':'+v for k,v in _reg.items())
out+=['Public Function IlRegion(ByVal f As String) As String','    Dim s As String, p As Long, q As Long']
for i in range(0,len(_rs),800): out.append('    s = s & "%s"'%_rs[i:i+800])
out+=['    p = InStr(";" & s & ";", ";" & f & ":")','    If p = 0 Then Exit Function','    q = InStr(p + Len(f), s & ";", ";")','    IlRegion = Mid$(s, p + Len(f) + 1, q - p - Len(f) - 1)','End Function','']
pathlib.Path(__file__).resolve().parent.joinpath('src/Otokat_gen.vba').write_text('\n'.join(out)+'\n',encoding='utf-8')
print(len(K2),len(BASE),len(DASH),len(REP),len(AUD),len(PRA),len(cmds))
