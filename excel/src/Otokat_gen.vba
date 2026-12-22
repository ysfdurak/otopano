' ÜRETİLDİ: gen_kat.py. Elle değiştirme.

Public Function K2Catalog() As Variant
    Dim s As String
    s = s & "stackC|Yığılmış sütun|Sütun ve çubuk|xx2|P|52|1" & vbLf
    s = s & "stack100C|%100 yığılmış sütun|Sütun ve çubuk|xx2|P|53|1" & vbLf
    s = s & "stackB|Yığılmış çubuk|Sütun ve çubuk|xx2|P|58|0" & vbLf
    s = s & "stack100B|%100 yığılmış çubuk|Sütun ve çubuk|xx2|P|59|0" & vbLf
    s = s & "cluster|Kümelenmiş sütun|Sütun ve çubuk|xx2|P|51|1" & vbLf
    s = s & "column|Sütun|Sütun ve çubuk|x|P|51|0" & vbLf
    s = s & "rank|İlk 10 sıralaması|Sütun ve çubuk|x|P|57|0" & vbLf
    s = s & "lollipop|Lolipop|Sütun ve çubuk|x|T|0|0" & vbLf
    s = s & "lineMark|İşaretli çizgi|Çizgi ve alan|d|P|65|1" & vbLf
    s = s & "area|Alan|Çizgi ve alan|d|P|1|1" & vbLf
    s = s & "cumul|Kümülatif|Çizgi ve alan|d|T|0|1" & vbLf
    s = s & "moving|Hareketli ortalama|Çizgi ve alan|d|T|0|1" & vbLf
    s = s & "yoy|Yıllara göre aylık kıyas|Çizgi ve alan|d|T|0|1" & vbLf
    s = s & "lineStack|Yığılmış alan|Çizgi ve alan|dx2|P|76|1" & vbLf
    s = s & "area100|%100 yığılmış alan|Çizgi ve alan|dx2|P|77|1" & vbLf
    s = s & "multiLine|Çok seri çizgi|Çizgi ve alan|dx2|P|4|1" & vbLf
    s = s & "pie|Pasta|Pay ve parça|x|P|5|0" & vbLf
    s = s & "donut|Halka|Pay ve parça|x|P|-4120|0" & vbLf
    s = s & "treemap|Ağaç haritası|Pay ve parça|x|T|0|1" & vbLf
    s = s & "sunburst|Güneş patlaması|Pay ve parça|xx2|T|0|0" & vbLf
    s = s & "funnel|Huni|Pay ve parça|x|T|0|0" & vbLf
    s = s & "pareto|Pareto|Pay ve parça|x|T|0|1" & vbLf
    s = s & "waterfall|Şelale|Pay ve parça|x|T|0|1" & vbLf
    s = s & "scatterL|Çizgili dağılım|İlişki|num2|T|0|0" & vbLf
    s = s & "bubble|Kabarcık|İlişki|xnum2|T|0|0" & vbLf
    s = s & "radar|Radar|İlişki|x|P|-4151|0" & vbLf
    s = s & "radarFill|Dolgulu radar|İlişki|x|P|82|0" & vbLf
    s = s & "box|Kutu|İlişki|xnum|T|0|1" & vbLf
    s = s & "combo|Birleşik sütun ve çizgi|Hedef ve kıyas|dnum2|T|0|1" & vbLf
    s = s & "bullet|Hedef çizgili çubuk|Hedef ve kıyas|xnum2|T|0|0" & vbLf
    s = s & "gauge|Gösterge|Hedef ve kıyas|num2g|T|0|0" & vbLf
    s = s & "dumbbell|Halter (iki ölçü farkı)|Hedef ve kıyas|xnum2|T|0|0" & vbLf
    s = s & "variance|Fark sütunu|Hedef ve kıyas|xnum2|T|0|1" & vbLf
    s = s & "slope|Eğim (ilk ve son yıl)|Hedef ve kıyas|xd|T|0|0" & vbLf
    s = s & "calendar|Takvim ısı haritası|Tablo|d|T|0|1" & vbLf
    s = s & "sparkT|Küçük çizgili tablo|Tablo|xd|T|0|1" & vbLf
    s = s & "kpiBig|KPI kartı|KPI|y|T|0|0" & vbLf
    s = s & "kpiDelta|KPI ve değişim|KPI|y|T|0|0" & vbLf
    s = s & "kpiSpark|KPI ve küçük çizgi|KPI|y|T|0|0" & vbLf
    s = s & "kpiTarget|KPI ve hedef|KPI|num2g|T|0|0" & vbLf
    s = s & "kpiProg|İlerleme çubuğu|KPI|num2g|T|0|0" & vbLf
    s = s & "kpiTop|En yüksek kartı|KPI|x|T|0|0" & vbLf
    s = s & "kpiLow|En düşük kartı|KPI|x|T|0|0" & vbLf
    s = s & "kpiStrip|KPI şeridi|KPI|y|T|0|0" & vbLf
    s = s & "mapBub|İl kabarcık haritası|Harita|il|T|0|1" & vbLf
    s = s & "dot|Nokta|Sütun ve çubuk|x|T|0|0" & vbLf
    s = s & "butterfly|Çift yönlü çubuk|Sütun ve çubuk|xnum2|T|0|0" & vbLf
    s = s & "varwidth|Değişken genişlikli sütun|Sütun ve çubuk|xnum2|T|0|1" & vbLf
    s = s & "marimekko|Marimekko|Pay ve parça|xx2|T|0|1" & vbLf
    s = s & "spectrum|Durum spektrumu|Pay ve parça|x|T|0|1" & vbLf
    s = s & "density|Yoğunluk eğrisi|İlişki|yraw|T|0|1" & vbLf
    s = s & "ecdf|Kümülatif dağılım|İlişki|yraw|T|0|0" & vbLf
    s = s & "regScatter|Eğilim çizgili dağılım|İlişki|num2|T|0|0" & vbLf
    s = s & "corr|Korelasyon matrisi|İlişki|nums|T|0|1" & vbLf
    s = s & "gantt|Gantt|Proje ve süreç|xdd|T|0|1" & vbLf
    s = s & "milestone|Kilometre taşı yol haritası|Proje ve süreç|xd|T|0|1" & vbLf
    s = s & "bottleneck|Süreç ve darboğaz|Proje ve süreç|xnum|T|0|0" & vbLf
    s = s & "ring|İlerleme halkası|Hedef ve kıyas|num2g|T|0|0" & vbLf
    s = s & "thermo|Termometre|Hedef ve kıyas|num2g|T|0|0" & vbLf
    s = s & "targetActual|Hedef ve gerçekleşen|Hedef ve kıyas|xnum2|T|0|0" & vbLf
    s = s & "deltaWf|Fark şelalesi|Hedef ve kıyas|xnum2|T|0|1" & vbLf
    s = s & "arrow|Önce ve sonra oku|Hedef ve kıyas|xnum2|T|0|1" & vbLf
    s = s & "stepDelta|Kademeli fark|Çizgi ve alan|d|T|0|1" & vbLf
    s = s & "forecast|Tahmin konisi|Çizgi ve alan|d|T|0|1" & vbLf
    s = s & "control|Kontrol grafiği|Çizgi ve alan|d|T|0|1" & vbLf
    s = s & "roll12|12 dönem kayan toplam|Çizgi ve alan|d|T|0|1" & vbLf
    s = s & "bump|Sıralama değişimi|Çizgi ve alan|dx2|T|0|1" & vbLf
    s = s & "smallMult|Küçük çoklu grafikler|Çizgi ve alan|dx2|T|0|1" & vbLf
    s = s & "season|Mevsimsellik tablosu|Tablo|d|T|0|1" & vbLf
    s = s & "genCard|Cinsiyet oran kartı|İnsan kaynakları|gen|T|0|0" & vbLf
    s = s & "genPicto|Piktogram cinsiyet|İnsan kaynakları|gen|T|0|0" & vbLf
    s = s & "genAge|Cinsiyet ve yaş|İnsan kaynakları|gennum|T|0|0" & vbLf
    s = s & "kpiRing|Halka ilerleme kartı|KPI|num2g|T|0|0" & vbLf
    s = s & "kpiSeg|Bölümlü hedef|KPI|num2g|T|0|0" & vbLf
    s = s & "kpiDuo|İkili karşılaştırma|KPI|num2g|T|0|0" & vbLf
    s = s & "kpiBars|KPI ve mini sütunlar|KPI|y|T|0|0" & vbLf
    s = s & "kpiBelow|Değer altı mini sütunlar|KPI|y|T|0|0" & vbLf
    s = s & "kpiArea|Alan trendi kartı|KPI|y|T|0|0" & vbLf
    s = s & "kpiGauge|Gauge hedefi kartı|KPI|num2g|T|0|0" & vbLf
    s = s & "mapTR|Türkiye il ve bölge haritası|Harita|gmap|T|0|1" & vbLf
    s = s & "world|Dünya haritası|Harita|gmap|T|0|1" & vbLf
    s = s & "mapEU|Avrupa haritası|Harita|gmap|T|0|1" & vbLf
    s = s & "mapUS|ABD haritası|Harita|gmap|T|0|1" & vbLf
    s = s & "mapDE|Almanya haritası|Harita|gmap|T|0|1" & vbLf
    s = s & "mapFR|Fransa haritası|Harita|gmap|T|0|1" & vbLf
    s = s & "mapGB|Birleşik Krallık haritası|Harita|gmap|T|0|1" & vbLf
    s = s & "mapCA|Kanada haritası|Harita|gmap|T|0|1" & vbLf
    s = s & "mapAU|Avustralya haritası|Harita|gmap|T|0|1" & vbLf
    s = s & "mapBR|Brezilya haritası|Harita|gmap|T|0|1" & vbLf
    s = s & "mapIN|Hindistan haritası|Harita|gmap|T|0|1" & vbLf
    s = s & "mapMX|Meksika haritası|Harita|gmap|T|0|1" & vbLf
    s = s & "mapES|İspanya haritası|Harita|gmap|T|0|1" & vbLf
    s = s & "mapIT|İtalya haritası|Harita|gmap|T|0|1" & vbLf
    s = s & "mapJP|Japonya haritası|Harita|gmap|T|0|1" & vbLf
    K2Catalog = Split(Left$(s, Len(s) - 1), vbLf)
End Function

Public Sub K_stackC()
    K2Run "stackC"
End Sub
Public Sub K_stack100C()
    K2Run "stack100C"
End Sub
Public Sub K_stackB()
    K2Run "stackB"
End Sub
Public Sub K_stack100B()
    K2Run "stack100B"
End Sub
Public Sub K_cluster()
    K2Run "cluster"
End Sub
Public Sub K_column()
    K2Run "column"
End Sub
Public Sub K_rank()
    K2Run "rank"
End Sub
Public Sub K_lollipop()
    K2Run "lollipop"
End Sub
Public Sub K_lineMark()
    K2Run "lineMark"
End Sub
Public Sub K_area()
    K2Run "area"
End Sub
Public Sub K_cumul()
    K2Run "cumul"
End Sub
Public Sub K_moving()
    K2Run "moving"
End Sub
Public Sub K_yoy()
    K2Run "yoy"
End Sub
Public Sub K_lineStack()
    K2Run "lineStack"
End Sub
Public Sub K_area100()
    K2Run "area100"
End Sub
Public Sub K_multiLine()
    K2Run "multiLine"
End Sub
Public Sub K_pie()
    K2Run "pie"
End Sub
Public Sub K_donut()
    K2Run "donut"
End Sub
Public Sub K_treemap()
    K2Run "treemap"
End Sub
Public Sub K_sunburst()
    K2Run "sunburst"
End Sub
Public Sub K_funnel()
    K2Run "funnel"
End Sub
Public Sub K_pareto()
    K2Run "pareto"
End Sub
Public Sub K_waterfall()
    K2Run "waterfall"
End Sub
Public Sub K_scatterL()
    K2Run "scatterL"
End Sub
Public Sub K_bubble()
    K2Run "bubble"
End Sub
Public Sub K_radar()
    K2Run "radar"
End Sub
Public Sub K_radarFill()
    K2Run "radarFill"
End Sub
Public Sub K_box()
    K2Run "box"
End Sub
Public Sub K_combo()
    K2Run "combo"
End Sub
Public Sub K_bullet()
    K2Run "bullet"
End Sub
Public Sub K_gauge()
    K2Run "gauge"
End Sub
Public Sub K_dumbbell()
    K2Run "dumbbell"
End Sub
Public Sub K_variance()
    K2Run "variance"
End Sub
Public Sub K_slope()
    K2Run "slope"
End Sub
Public Sub K_calendar()
    K2Run "calendar"
End Sub
Public Sub K_sparkT()
    K2Run "sparkT"
End Sub
Public Sub K_kpiBig()
    K2Run "kpiBig"
End Sub
Public Sub K_kpiDelta()
    K2Run "kpiDelta"
End Sub
Public Sub K_kpiSpark()
    K2Run "kpiSpark"
End Sub
Public Sub K_kpiTarget()
    K2Run "kpiTarget"
End Sub
Public Sub K_kpiProg()
    K2Run "kpiProg"
End Sub
Public Sub K_kpiTop()
    K2Run "kpiTop"
End Sub
Public Sub K_kpiLow()
    K2Run "kpiLow"
End Sub
Public Sub K_kpiStrip()
    K2Run "kpiStrip"
End Sub
Public Sub K_mapBub()
    K2Run "mapBub"
End Sub
Public Sub K_dot()
    K2Run "dot"
End Sub
Public Sub K_butterfly()
    K2Run "butterfly"
End Sub
Public Sub K_varwidth()
    K2Run "varwidth"
End Sub
Public Sub K_marimekko()
    K2Run "marimekko"
End Sub
Public Sub K_spectrum()
    K2Run "spectrum"
End Sub
Public Sub K_density()
    K2Run "density"
End Sub
Public Sub K_ecdf()
    K2Run "ecdf"
End Sub
Public Sub K_regScatter()
    K2Run "regScatter"
End Sub
Public Sub K_corr()
    K2Run "corr"
End Sub
Public Sub K_gantt()
    K2Run "gantt"
End Sub
Public Sub K_milestone()
    K2Run "milestone"
End Sub
Public Sub K_bottleneck()
    K2Run "bottleneck"
End Sub
Public Sub K_ring()
    K2Run "ring"
End Sub
Public Sub K_thermo()
    K2Run "thermo"
End Sub
Public Sub K_targetActual()
    K2Run "targetActual"
End Sub
Public Sub K_deltaWf()
    K2Run "deltaWf"
End Sub
Public Sub K_arrow()
    K2Run "arrow"
End Sub
Public Sub K_stepDelta()
    K2Run "stepDelta"
End Sub
Public Sub K_forecast()
    K2Run "forecast"
End Sub
Public Sub K_control()
    K2Run "control"
End Sub
Public Sub K_roll12()
    K2Run "roll12"
End Sub
Public Sub K_bump()
    K2Run "bump"
End Sub
Public Sub K_smallMult()
    K2Run "smallMult"
End Sub
Public Sub K_season()
    K2Run "season"
End Sub
Public Sub K_genCard()
    K2Run "genCard"
End Sub
Public Sub K_genPicto()
    K2Run "genPicto"
End Sub
Public Sub K_genAge()
    K2Run "genAge"
End Sub
Public Sub K_kpiRing()
    K2Run "kpiRing"
End Sub
Public Sub K_kpiSeg()
    K2Run "kpiSeg"
End Sub
Public Sub K_kpiDuo()
    K2Run "kpiDuo"
End Sub
Public Sub K_kpiBars()
    K2Run "kpiBars"
End Sub
Public Sub K_kpiBelow()
    K2Run "kpiBelow"
End Sub
Public Sub K_kpiArea()
    K2Run "kpiArea"
End Sub
Public Sub K_kpiGauge()
    K2Run "kpiGauge"
End Sub
Public Sub K_mapTR()
    K2Run "mapTR"
End Sub
Public Sub K_world()
    K2Run "world"
End Sub
Public Sub K_mapEU()
    K2Run "mapEU"
End Sub
Public Sub K_mapUS()
    K2Run "mapUS"
End Sub
Public Sub K_mapDE()
    K2Run "mapDE"
End Sub
Public Sub K_mapFR()
    K2Run "mapFR"
End Sub
Public Sub K_mapGB()
    K2Run "mapGB"
End Sub
Public Sub K_mapCA()
    K2Run "mapCA"
End Sub
Public Sub K_mapAU()
    K2Run "mapAU"
End Sub
Public Sub K_mapBR()
    K2Run "mapBR"
End Sub
Public Sub K_mapIN()
    K2Run "mapIN"
End Sub
Public Sub K_mapMX()
    K2Run "mapMX"
End Sub
Public Sub K_mapES()
    K2Run "mapES"
End Sub
Public Sub K_mapIT()
    K2Run "mapIT"
End Sub
Public Sub K_mapJP()
    K2Run "mapJP"
End Sub
Public Sub K_line()
    K2RunBase "line"
End Sub
Public Sub K_bar()
    K2RunBase "bar"
End Sub
Public Sub K_share()
    K2RunBase "share"
End Sub
Public Sub K_heat()
    K2RunBase "heat"
End Sub
Public Sub K_hist()
    K2RunBase "hist"
End Sub
Public Sub K_scatter()
    K2RunBase "scatter"
End Sub
Public Sub D_genel()
    K2Sablon "genel"
End Sub
Public Sub D_yonetim()
    K2Sablon "yonetim"
End Sub
Public Sub D_satis()
    K2Sablon "satis"
End Sub
Public Sub D_finans()
    K2Sablon "finans"
End Sub
Public Sub D_operasyon()
    K2Sablon "operasyon"
End Sub
Public Sub D_ik()
    K2Sablon "ik"
End Sub
Public Sub D_stok()
    K2Sablon "stok"
End Sub
Public Sub D_bolge()
    K2Sablon "bolge"
End Sub
Public Sub D_pazarlama()
    K2Sablon "pazarlama"
End Sub
Public Sub D_musteri()
    K2Sablon "musteri"
End Sub
Public Sub D_uretim()
    K2Sablon "uretim"
End Sub
Public Sub D_proje()
    K2Sablon "proje"
End Sub
Public Sub D_satinalma()
    K2Sablon "satinalma"
End Sub
Public Sub R_yonetim()
    K2Rapor "yonetim", "Yönetim özeti"
End Sub
Public Sub R_aylik()
    K2Rapor "aylik", "Aylık performans"
End Sub
Public Sub R_donem()
    K2Rapor "donem", "Dönem karşılaştırma"
End Sub
Public Sub R_enler()
    K2Rapor "enler", "En iyi ve en kötü"
End Sub
Public Sub R_kirilim()
    K2Rapor "kirilim", "Kırılım raporu"
End Sub
Public Sub R_ozet()
    K2Rapor "ozet", "Özet tablo"
End Sub
Public Sub R_hedef()
    K2Rapor "hedef", "Hedef ve gerçekleşen"
End Sub
Public Sub R_kalite()
    K2Rapor "kalite", "Veri kalitesi"
End Sub
Public Sub R_satis()
    K2Rapor "satis", "Satış raporu"
End Sub
Public Sub R_finans()
    K2Rapor "finans", "Finans raporu"
End Sub
Public Sub R_ik()
    K2Rapor "ik", "İnsan kaynakları raporu"
End Sub
Public Sub R_stok()
    K2Rapor "stok", "Stok raporu"
End Sub
Public Sub R_projerap()
    K2Rapor "projerap", "Proje raporu"
End Sub
Public Sub R_genelrap()
    K2Rapor "genelrap", "Genel rapor"
End Sub

Private Function KatalogCommands() As Variant
    Dim s As String
    s = s & "K_line|Çizgi" & vbLf
    s = s & "K_bar|Çubuk" & vbLf
    s = s & "K_share|Pay" & vbLf
    s = s & "K_heat|Isı tablosu" & vbLf
    s = s & "K_hist|Histogram" & vbLf
    s = s & "K_scatter|Dağılım" & vbLf
    s = s & "K_stackC|Yığılmış sütun" & vbLf
    s = s & "K_stack100C|%100 yığılmış sütun" & vbLf
    s = s & "K_stackB|Yığılmış çubuk" & vbLf
    s = s & "K_stack100B|%100 yığılmış çubuk" & vbLf
    s = s & "K_cluster|Kümelenmiş sütun" & vbLf
    s = s & "K_column|Sütun" & vbLf
    s = s & "K_rank|İlk 10 sıralaması" & vbLf
    s = s & "K_lollipop|Lolipop" & vbLf
    s = s & "K_dot|Nokta" & vbLf
    s = s & "K_butterfly|Çift yönlü çubuk" & vbLf
    s = s & "K_varwidth|Değişken genişlikli sütun" & vbLf
    s = s & "K_lineMark|İşaretli çizgi" & vbLf
    s = s & "K_area|Alan" & vbLf
    s = s & "K_cumul|Kümülatif" & vbLf
    s = s & "K_moving|Hareketli ortalama" & vbLf
    s = s & "K_yoy|Yıllara göre aylık kıyas" & vbLf
    s = s & "K_lineStack|Yığılmış alan" & vbLf
    s = s & "K_area100|%100 yığılmış alan" & vbLf
    s = s & "K_multiLine|Çok seri çizgi" & vbLf
    s = s & "K_stepDelta|Kademeli fark" & vbLf
    s = s & "K_forecast|Tahmin konisi" & vbLf
    s = s & "K_control|Kontrol grafiği" & vbLf
    s = s & "K_roll12|12 dönem kayan toplam" & vbLf
    s = s & "K_bump|Sıralama değişimi" & vbLf
    s = s & "K_smallMult|Küçük çoklu grafikler" & vbLf
    s = s & "K_pie|Pasta" & vbLf
    s = s & "K_donut|Halka" & vbLf
    s = s & "K_treemap|Ağaç haritası" & vbLf
    s = s & "K_sunburst|Güneş patlaması" & vbLf
    s = s & "K_funnel|Huni" & vbLf
    s = s & "K_pareto|Pareto" & vbLf
    s = s & "K_waterfall|Şelale" & vbLf
    s = s & "K_marimekko|Marimekko" & vbLf
    s = s & "K_spectrum|Durum spektrumu" & vbLf
    s = s & "K_scatterL|Çizgili dağılım" & vbLf
    s = s & "K_bubble|Kabarcık" & vbLf
    s = s & "K_radar|Radar" & vbLf
    s = s & "K_radarFill|Dolgulu radar" & vbLf
    s = s & "K_box|Kutu" & vbLf
    s = s & "K_density|Yoğunluk eğrisi" & vbLf
    s = s & "K_ecdf|Kümülatif dağılım" & vbLf
    s = s & "K_regScatter|Eğilim çizgili dağılım" & vbLf
    s = s & "K_corr|Korelasyon matrisi" & vbLf
    s = s & "K_combo|Birleşik sütun ve çizgi" & vbLf
    s = s & "K_bullet|Hedef çizgili çubuk" & vbLf
    s = s & "K_gauge|Gösterge" & vbLf
    s = s & "K_dumbbell|Halter (iki ölçü farkı)" & vbLf
    s = s & "K_variance|Fark sütunu" & vbLf
    s = s & "K_slope|Eğim (ilk ve son yıl)" & vbLf
    s = s & "K_ring|İlerleme halkası" & vbLf
    s = s & "K_thermo|Termometre" & vbLf
    s = s & "K_targetActual|Hedef ve gerçekleşen" & vbLf
    s = s & "K_deltaWf|Fark şelalesi" & vbLf
    s = s & "K_arrow|Önce ve sonra oku" & vbLf
    s = s & "K_gantt|Gantt" & vbLf
    s = s & "K_milestone|Kilometre taşı yol haritası" & vbLf
    s = s & "K_bottleneck|Süreç ve darboğaz" & vbLf
    s = s & "K_calendar|Takvim ısı haritası" & vbLf
    s = s & "K_sparkT|Küçük çizgili tablo" & vbLf
    s = s & "K_season|Mevsimsellik tablosu" & vbLf
    s = s & "K_genCard|Cinsiyet oran kartı" & vbLf
    s = s & "K_genPicto|Piktogram cinsiyet" & vbLf
    s = s & "K_genAge|Cinsiyet ve yaş" & vbLf
    s = s & "K_kpiBig|KPI kartı" & vbLf
    s = s & "K_kpiDelta|KPI ve değişim" & vbLf
    s = s & "K_kpiSpark|KPI ve küçük çizgi" & vbLf
    s = s & "K_kpiTarget|KPI ve hedef" & vbLf
    s = s & "K_kpiProg|İlerleme çubuğu" & vbLf
    s = s & "K_kpiTop|En yüksek kartı" & vbLf
    s = s & "K_kpiLow|En düşük kartı" & vbLf
    s = s & "K_kpiStrip|KPI şeridi" & vbLf
    s = s & "K_kpiRing|Halka ilerleme kartı" & vbLf
    s = s & "K_kpiSeg|Bölümlü hedef" & vbLf
    s = s & "K_kpiDuo|İkili karşılaştırma" & vbLf
    s = s & "K_kpiBars|KPI ve mini sütunlar" & vbLf
    s = s & "K_kpiBelow|Değer altı mini sütunlar" & vbLf
    s = s & "K_kpiArea|Alan trendi kartı" & vbLf
    s = s & "K_kpiGauge|Gauge hedefi kartı" & vbLf
    s = s & "K_mapBub|İl kabarcık haritası" & vbLf
    s = s & "K_mapTR|Türkiye il ve bölge haritası" & vbLf
    s = s & "K_world|Dünya haritası" & vbLf
    s = s & "K_mapEU|Avrupa haritası" & vbLf
    s = s & "K_mapUS|ABD haritası" & vbLf
    s = s & "K_mapDE|Almanya haritası" & vbLf
    s = s & "K_mapFR|Fransa haritası" & vbLf
    s = s & "K_mapGB|Birleşik Krallık haritası" & vbLf
    s = s & "K_mapCA|Kanada haritası" & vbLf
    s = s & "K_mapAU|Avustralya haritası" & vbLf
    s = s & "K_mapBR|Brezilya haritası" & vbLf
    s = s & "K_mapIN|Hindistan haritası" & vbLf
    s = s & "K_mapMX|Meksika haritası" & vbLf
    s = s & "K_mapES|İspanya haritası" & vbLf
    s = s & "K_mapIT|İtalya haritası" & vbLf
    s = s & "K_mapJP|Japonya haritası" & vbLf
    s = s & "D_genel|Genel özet" & vbLf
    s = s & "D_yonetim|Yönetim panosu" & vbLf
    s = s & "D_satis|Satış panosu" & vbLf
    s = s & "D_finans|Finans panosu" & vbLf
    s = s & "D_operasyon|Operasyon panosu" & vbLf
    s = s & "D_ik|İnsan kaynakları panosu" & vbLf
    s = s & "D_stok|Stok panosu" & vbLf
    s = s & "D_bolge|Bölge panosu" & vbLf
    s = s & "D_pazarlama|Pazarlama panosu" & vbLf
    s = s & "D_musteri|Müşteri panosu" & vbLf
    s = s & "D_uretim|Üretim panosu" & vbLf
    s = s & "D_proje|Proje panosu" & vbLf
    s = s & "D_satinalma|Satın alma panosu" & vbLf
    s = s & "R_yonetim|Yönetim özeti" & vbLf
    s = s & "R_aylik|Aylık performans" & vbLf
    s = s & "R_donem|Dönem karşılaştırma" & vbLf
    s = s & "R_enler|En iyi ve en kötü" & vbLf
    s = s & "R_kirilim|Kırılım raporu" & vbLf
    s = s & "R_ozet|Özet tablo" & vbLf
    s = s & "R_hedef|Hedef ve gerçekleşen" & vbLf
    s = s & "R_kalite|Veri kalitesi" & vbLf
    s = s & "R_satis|Satış raporu" & vbLf
    s = s & "R_finans|Finans raporu" & vbLf
    s = s & "R_ik|İnsan kaynakları raporu" & vbLf
    s = s & "R_stok|Stok raporu" & vbLf
    s = s & "R_projerap|Proje raporu" & vbLf
    s = s & "R_genelrap|Genel rapor" & vbLf
    s = s & "X_DisBaglanti|Dış bağlantıları listele" & vbLf
    s = s & "X_BaglantiKir|Dış bağlantıları kır" & vbLf
    s = s & "X_GizliSatirSutun|Gizli satır ve sütunları listele" & vbLf
    s = s & "X_GizliSayfaListe|Gizli sayfaları listele" & vbLf
    s = s & "X_BirlesikSec|Birleştirilmiş hücreleri seç" & vbLf
    s = s & "X_GomuluSabit|İçinde sabit sayı olan formüller" & vbLf
    s = s & "X_AdListesi|Adlandırılmış aralıklar ve bozuklar" & vbLf
    s = s & "X_DogrulamaIhlal|Doğrulama kuralına uymayanlar" & vbLf
    s = s & "X_Dongusel|Döngüsel başvuruları bul" & vbLf
    s = s & "X_OncuIz|Öncülleri izle" & vbLf
    s = s & "X_ArdilIz|Ardılları izle" & vbLf
    s = s & "X_IzTemizle|İz oklarını temizle" & vbLf
    s = s & "X_FormulGoster|Formülleri göster veya gizle" & vbLf
    s = s & "X_EnUzun|En uzun formüller" & vbLf
    s = s & "X_Volatile|Her hesapta yenilenen formüller" & vbLf
    s = s & "X_HataOzeti|Hata türü özeti" & vbLf
    s = s & "X_QrKod|QR kod ekle" & vbLf
    s = s & "X_Barkod|Barkod ekle (Code 128)" & vbLf
    s = s & "X_RenkSec|Renk seçici: rengi uygula veya kodunu al" & vbLf
    s = s & "X_OnayKutusu|Onay kutusu ekle" & vbLf
    s = s & "X_Icindekiler|Sayfa içindekiler listesi" & vbLf
    s = s & "X_AcilirListe|Açılır liste ekle" & vbLf
    s = s & "X_ResimliDogrulama|Resimli doğrulama" & vbLf
    s = s & "X_VFormul|Formülleri vurgula" & vbLf
    s = s & "X_VHata|Hatalı hücreleri vurgula" & vbLf
    s = s & "X_VDisBaglanti|Dış bağlantılı formülleri vurgula" & vbLf
    s = s & "X_VSabit|Sabit değerleri vurgula" & vbLf
    s = s & "X_VBos|Boş hücreleri vurgula" & vbLf
    s = s & "X_VTutarsiz|Tutarsız formülleri vurgula" & vbLf
    s = s & "X_VDogrulama|Doğrulamalı hücreleri vurgula" & vbLf
    s = s & "X_VKosullu|Koşullu biçimli hücreleri vurgula" & vbLf
    s = s & "X_VKilitli|Kilitli hücreleri vurgula" & vbLf
    s = s & "X_VKilitsiz|Kilitsiz hücreleri vurgula" & vbLf
    s = s & "X_VHataSatir|Hatalı satırları vurgula" & vbLf
    s = s & "X_VTemizle|Vurguları temizle" & vbLf
    s = s & "X_FormulHaritasi|Formül haritası özeti" & vbLf
    s = s & "X_GorunurSec|Görünür hücreleri seç" & vbLf
    s = s & "X_FormulMetin|Formülleri metin olarak çıkar" & vbLf
    s = s & "X_KopruListe|Köprüleri listele" & vbLf
    s = s & "X_YorumListe|Yorum ve notları listele" & vbLf
    s = s & "X_SayfaListe|Sayfaları listele" & vbLf
    s = s & "X_KorumaOzeti|Sayfa koruma özeti" & vbLf
    s = s & "X_KomutAra|Ne yapmak istiyorsun? (komut ara)" & vbLf
    s = s & "X_YoneticiOzeti|Yönetici özeti (veriye göre otomatik)" & vbLf
    s = s & "X_ToplamDenetle|Rapordaki toplamları denetle (tutuyor mu)" & vbLf
    s = s & "X_SablondanKur|Şablondan kur (hazır dashboard şablonu)" & vbLf
    s = s & "Otoformul_Liste|Bütün komutlar" & vbLf
    s = s & "X_GeriAl|Son işlemi geri al" & vbLf
    s = s & "X_OtoSigdir|Otomatik sığdır" & vbLf
    s = s & "X_TabloBicim|Hızlı tablo biçimlendir" & vbLf
    s = s & "X_BosDoldur|Boşlukları doldur" & vbLf
    s = s & "X_DesenBul|Desenle bul" & vbLf
    s = s & "X_HucreTekrar|Hücrede tekrarları kaldır" & vbLf
    s = s & "F_CumleDuzeni|Cümle düzeni" & vbLf
    s = s & "F_BasaSona|Başa veya sona ekle" & vbLf
    s = s & "X_BenzersizVurgula|Benzersizleri vurgula" & vbLf
    s = s & "X_TarihSec|Tarih seçici (takvimden seç)" & vbLf
    s = s & "F_TarihKontrol|Tarih kontrolü" & vbLf
    s = s & "X_TarihHiyerarsi|Tarih hiyerarşisi oluştur" & vbLf
    s = s & "F_YilCeyrek|Yıl ve çeyrek etiketi" & vbLf
    s = s & "F_AyBasi|Ay başı" & vbLf
    s = s & "X_SayfalarBirlestir|Sayfaları alt alta birleştir" & vbLf
    s = s & "X_TablolarBirlestir|Seçili tabloları alt alta birleştir" & vbLf
    s = s & "X_CokluArama|Çoklu arama" & vbLf
    s = s & "X_GrupOzet|Grupla ve özetle" & vbLf
    s = s & "F_HareketliOrt|Hareketli ortalama" & vbLf
    s = s & "F_OncekiFark|Önceki satırdan fark" & vbLf
    s = s & "F_ZPuani|Z puanı" & vbLf
    s = s & "F_Aykiri|Aykırı değer (3 standart sapma)" & vbLf
    s = s & "F_Olcekle|0 ile 1 arasına ölçekle" & vbLf
    s = s & "F_YuzdelikSira|Yüzdelik sıra" & vbLf
    s = s & "F_EnBuyugeOran|En büyüğe oran" & vbLf
    s = s & "F_Oran|Oran veya marj (A / B)" & vbLf
    s = s & "F_Iceriyor|Metin içeriyor mu" & vbLf
    s = s & "F_AralikGrubu|Aralık grubu" & vbLf
    s = s & "F_GrupPay|Grup içindeki pay" & vbLf
    s = s & "F_GrupSira|Grup içindeki sıra" & vbLf
    s = s & "F_GrupBirikimli|Grup içinde birikimli" & vbLf
    s = s & "F_GrupSay|Gruptaki kayıt sayısı" & vbLf
    s = s & "X_FormulPaketi|Formül paketini bu kitaba ekle (=OTO.)" & vbLf
    s = s & "X_FormulDosyasi|Makrosuz formül dosyası oluştur" & vbLf
    s = s & "X_EskiExcelDenetimi|Eski Excel uyumluluk denetimi" & vbLf
    s = s & "X_ExcelSurumu|Excel sürümü ve eski Excel modu" & vbLf
    KatalogCommands = Split(Left$(s, Len(s) - 1), vbLf)
End Function

Private Function KatalogGroups() As Variant
    Dim b As Long, s As String
    b = UBound(BaseCommands()) + UBound(ExtraCommands()) + 2
    s = s & "Temel grafikler|" & (b + 0) & "|" & (b + 5) & vbLf
    s = s & "Sütun ve çubuk|" & (b + 6) & "|" & (b + 16) & vbLf
    s = s & "Çizgi ve alan|" & (b + 17) & "|" & (b + 30) & vbLf
    s = s & "Pay ve parça|" & (b + 31) & "|" & (b + 39) & vbLf
    s = s & "İlişki|" & (b + 40) & "|" & (b + 48) & vbLf
    s = s & "Hedef ve kıyas|" & (b + 49) & "|" & (b + 59) & vbLf
    s = s & "Proje ve süreç|" & (b + 60) & "|" & (b + 62) & vbLf
    s = s & "Tablo|" & (b + 63) & "|" & (b + 65) & vbLf
    s = s & "İnsan kaynakları|" & (b + 66) & "|" & (b + 68) & vbLf
    s = s & "KPI|" & (b + 69) & "|" & (b + 83) & vbLf
    s = s & "Harita|" & (b + 84) & "|" & (b + 99) & vbLf
    s = s & "Dashboard şablonları|" & (b + 100) & "|" & (b + 112) & vbLf
    s = s & "Raporlar|" & (b + 113) & "|" & (b + 126) & vbLf
    s = s & "Formül denetimi: ek|" & (b + 127) & "|" & (b + 142) & vbLf
    s = s & "Pratik: ek|" & (b + 143) & "|" & (b + 149) & vbLf
    s = s & "Formül denetimi: vurgula|" & (b + 150) & "|" & (b + 161) & vbLf
    s = s & "Formül denetimi: liste|" & (b + 162) & "|" & (b + 168) & vbLf
    s = s & "Hızlı|" & (b + 169) & "|" & (b + 174) & vbLf
    s = s & "Temizle ve ayıkla: ek|" & (b + 175) & "|" & (b + 181) & vbLf
    s = s & "Tarih: araçlar|" & (b + 182) & "|" & (b + 186) & vbLf
    s = s & "Birleştir ve özetle|" & (b + 187) & "|" & (b + 190) & vbLf
    s = s & "İstatistik ve sütun hesabı|" & (b + 191) & "|" & (b + 200) & vbLf
    s = s & "Grup hesabı|" & (b + 201) & "|" & (b + 204) & vbLf
    s = s & "Formül paketi ve Excel sürümü|" & (b + 205) & "|" & (b + 208) & vbLf
    KatalogGroups = Split(Left$(s, Len(s) - 1), vbLf)
End Function

Public Function MapData(ByVal id As String) As String
    Select Case id
        Case "tr": MapData = MapData_tr()
        Case "world": MapData = MapData_world()
        Case "eu": MapData = MapData_eu()
        Case "us": MapData = MapData_us()
        Case "de": MapData = MapData_de()
        Case "fr": MapData = MapData_fr()
        Case "gb": MapData = MapData_gb()
        Case "ca": MapData = MapData_ca()
        Case "au": MapData = MapData_au()
        Case "br": MapData = MapData_br()
        Case "in": MapData = MapData_in()
        Case "mx": MapData = MapData_mx()
        Case "es": MapData = MapData_es()
        Case "it": MapData = MapData_it()
        Case "jp": MapData = MapData_jp()
    End Select
End Function

Private Function MapData_tr() As String
    Dim s As String
    s = s & "1295|573"
    s = s & vbLf
    s = s & "Bursa|656a5n675h5u545u4q5i4g4k4o475z4h6h4b68456b4179437i3y7x457p497d537f5p6s5l6d6b656a"
    s = s & vbLf
    s = s & "Aydın|28be27ar1wal2bak2da72ma82x9x3aa34aa04e9r4y9v5aa654aa59ax4sbc45b53tba3ab92naz2ibb28be"
    s = s & vbLf
    s = s & "Çanakkale|0k630v4v154u1d4f21402e43323y31453d4d314q375k2o5s275i1q5n1i5z0k63,0x4o154c1342293n2b3f233a2i372d3m0x4o"
    s = s & vbLf
    s = s & "Erzincan|o27znu7snh7tnl77ne6lno64ng5ynk5so65so85kpr61q95mr45iqw5qrh5yrl6dry6pq26lq36rpr70pn6sod79oa7hoi7lo87qno7gny7ro47qo27z"
    s = s & vbLf
    s = s & "Düzce|a8409q3z9q3p9k3p9x2zah2xap35b936b53hao3jak3za840"
    s = s & vbLf
    s = s & "Çorum|fl5rf855fn4rfk43fa3qfw3nfq30g12ngh2mha37h53rha44hn43i54hhu56hh58hf5qgg5ug15qfr5xfl5r"
    s = s & vbLf
    s = s & "Elazığ|pp9top9pof9ho89knj99ns8qo48ro184o888o88ooi8how8noy8hpm8pp995px8yq594qb92qc8sq58xpk8rpp8kq98hqe7tqn7wr27mr087r98kqv8zr49bqh9aqc9kpp9t"
    s = s & vbLf
    s = s & "Manisa|4v9t4p9s4s9k4i9a3o8y3k983c8w2i8g2b7x337h2y6k3w6r4b7g5a7b5b7i5q7m5y895f8j5a995h9j529v4v9t"
    s = s & vbLf
    s = s & "Gaziantep|lxdnlqdjlmdoljdel4d8kwcwkcdgjvd4ksc8l3cpmdbsmvbxmkcemkcomzdfm6dqlxdn"
    s = s & vbLf
    s = s & "Isparta|99bx8zb98kb389ap7qau8ga09u96aoaba2aiaab2a1bda0bt9dc199bx,9dan9ha5999l919t99a494ak9aar9dan"
    s = s & vbLf
    s = s & "Edirne|1n3f0v3d0v331h2m1h1w221p21101m0m230h25072r062r0s2k122q142g1o2j211z2f232j213c1n3f"
    s = s & vbLf
    s = s & "Siirt|ucb5u8aytyaytyant9aftoa7tv9ruh9zut9tvrajw7acwbaqw7b0vnaqvdatv3b8ucb5"
    s = s & vbLf
    s = s & "Karabük|co3nce3lc935c035c12od61zdm1wdt2adf2ide2udn32dn39d53acu3pco3n"
    s = s & vbLf
    s = s & "Rize|rb4brb3uqz37rf33sn2dsy2ssh3jrs44rb4b"
    s = s & vbLf
    s = s & "Van|wvaqwcapw9advzabvv94w293w59dwl9dww91wv8qwj8jwn8bxi7swz7nwl7uw87qwm72wd6zwx6qxi75xp6qy46ryg7ayc7jyn7yyr90z593yqa1yqa8z5afylanykaay4alwvaq"
    s = s & vbLf
    s = s & "Osmaniye|jld3j6d0j4cjiscnj8bejkbdjebjjkbmjic8k2c5kdcijxd5jld3"
    s = s & vbLf
    s = s & "Burdur|6acw6dco68cl6tbo6nbi6mb488aq8jb48xba97by91c77ubx73cb70cp6pco6acw"
    s = s & vbLf
    s = s & "Hakkâri|yzccyubzz3bzyzbpylbjy7bvxdbux2bgxeary2anyjacyjapz6agziakzhb6zzblzwbtyzcc"
    s = s & vbLf
    s = s & "Bitlis|vpaduu9rug9xtw9qtq91th8yue8uud8eus84w07yw47pwj83v78fv88quy90vu96vxacvpad"
    s = s & vbLf
    s = s & "Erzurum|ti7btc73ss73sh6urr6yrn6vs06nrm6cri5wr05nre5lru57ru4zrn52rc4tri4crz3vsh3kst3qsw47t046t73vtm3xts3rtw35uh37v43nv34aup4lu94ov85huq5vv76fuh7ctq7lti7b"
    s = s & vbLf
    s = s & "Konya|c2deb9cnaubzajc4a2bua3beaab6aebkavbaadahaoa9a29fat8zal8sb187au7uba7sbk87bx82cg87dc7je289do8bdj8kdo91e098dqa4e3apfeamfzb9fubvg3cff8cqf9c7eyc2epbeeabhdxbxdnbocwc5clcqczd3c8dkc2de"
    s = s & vbLf
    s = s & "Artvin|sw42sv3psi3ft02sso2at51ttm21tu1tuu1wv129uj35tu34tr3psw42"
    s = s & vbLf
    s = s & "Afyonkarahisar|79ar6zaj70ab7r9q7m9b7a927j8m86818b7n8n7d8v7m9e7na57aae7pas7sas81b086ak8rar8ya09e9v979m978f9y7oat79ar"
    s = s & vbLf
    s = s & "Amasya|hw54i64fhp42ha42hc36hm3di23ai23ij53sjf3ejp3gjm3mjy3ujs3xjt4bjh4bjj4hjb4oio4lii4vhz58hu59hw54"
    s = s & vbLf
    s = s & "Ordu|m24tm34glf4dla42kq3zkb3nl731lu3dm931mb3amv3gmn41ms4bn24cmp4jml4um94rm94ym24t"
    s = s & vbLf
    s = s & "Bayburt|px5ops5lq753q44qql4brf4dre4zro53rv4zra5kqp5gqa5iq25rpx5o"
    s = s & vbLf
    s = s & "Gümüşhane|pq5ypd5xoe5eog52or4so54eov3tpu4eq33yq245q94bqf42qk4cq94bpz4rq552ps5eps5mq35upq5y"
    s = s & vbLf
    s = s & "Kırıkkale|e877e76wdy6ne363e75ven5oej5dev4zfd5bfn5wfe5zfg68f26qe877"
    s = s & vbLf
    s = s & "Zonguldak|b835aq34ai2waq2gbs1wc41yc82hc02oby35b835"
    s = s & vbLf
    s = s & "Sinop|gq2pga2lg628gm1ofy1mfw12gs15h70qhm1li41uhx2bi02jhp2shg2egy2tgq2p"
    s = s & vbLf
    s = s & "Denizli|5tct5nc955by4vbg4ub95dar54ab5ca5539x5g9k689m6i9g6w9n709979947l9c7p9r6za96xal79at6lb36lbk6rbn62cu5tct"
    s = s & vbLf
    s = s & "Şırnak|u0cau0c5tsc6tubru9bmucb9v4b8vnarw7b2weaqxfasx4b5x4brwsbmwebrw6bmvpc7vaccv9c1uybyulc9u3cfu0ca"
    s = s & vbLf
    s = s & "Mardin|r4czqiborgbmrnberybds0b2sfb9sob4svbltjblu6b4u9b7u8blttbptrc8tzc7txcftmcks7cirad2r4cz"
    s = s & vbLf
    s = s & "Kırşehir|fh8fea7aeu70f96dfk68g46lg66zgh78gd7kgl7lfy8ifq8ffl8mfh8f"
    s = s & vbLf
    s = s & "Muş|t68xt18msq8lsv80t47vsm78tb75tm7ktt7kui7eut6sv46rvr7xux80ud8au98fuf8iuc8ttk8vt995t68x"
    s = s & vbLf
    s = s & "Iğdır|y15tx35mwv5qwu5dwg54x54xxo55ye50zd5sz35ky15t"
    s = s & vbLf
    s = s & "Ankara|en8vei8jee8pe88jeb85e27sdx7xdb7hcf86bi83b97qbq7ebb67bh60b35kaj5f9o5i9j579x53a44oas4ybk4uch4bcb44cg42dh48de4gdw4ze44sep4zei5bel5oe45udw6me66ye97het81f081er89ev8ken8v"
    s = s & vbLf
    s = s & "Çankırı|f151ec4re14rdy4ydf4edi47cr40cr3sd73cdl3ddo37e137e63gee38ez38ew3rfd3ufm4rff50f151"
    s = s & vbLf
    s = s & "İstanbul|6q3a6c2w6m2d7v2p7g30792w71306v3d6q3a,5q2x542m4h2n4u1f642a6i2c692u672p662w5q2x"
    s = s & vbLf
    s = s & "Sivas|kj99ke8xkw84kh7sk17ziz7tis7hj578jd6piz60k95wkh5al257lq5em14vmn4vmo4mn04in358o65lo55qng5rnf5znn64nc6tnk75ng7smf7zmc88lu85m08pll96kj99"
    s = s & vbLf
    s = s & "Tunceli|pd8kp58cor8bor87oi8coj84oc87o87qok7io97fpn6vps72q66mqm6rr66mra6sqy70r075qj7aqg7sq97wqf88qb8dpv8gpu88po86pt8fpl8mpd8k"
    s = s & vbLf
    s = s & "Mersin|cjf8cfehd7eddfe4doe6d4dedhdidod9ekd0eud2glc2gpcbh3cgh0cwhbd0hedkgzdngedhfme3f9eoeteoemeycjf8"
    s = s & vbLf
    s = s & "Bartın|ca2fc61yby1ud419dc1md71xca2f"
    s = s & vbLf
    s = s & "Tekirdağ|2f3k2j36222z232f2h292k1s341v3e243r213v1n4s1f4e2d4f2s3k2p333c2f3k"
    s = s & vbLf
    s = s & "Yozgat|hj89h986h17ig86ygc6ug56jfj6aff60g25sgh5whg5rhj59hz58ia5liv5ljb6kj476ig7pi27si382hj89"
    s = s & vbLf
    s = s & "Balıkesir|4a7b3x6p346h2b6h1q6v1j6n28631l5z1r5o285k2p5u355m3b5c344o3g4d45494l494d4i4p5k535v5g5v5m695z695n6w57705a7a4h7f4a7b,40463v3v4d414046"
    s = s & vbLf
    s = s & "Bolu|9a55904s964d9m4b9n40al41am3pb93hbb39c836cd3mcp3qcp40c944ce4abl4sar4xa54m9z4n9v529a55"
    s = s & vbLf
    s = s & "Kayseri|hzb9hkb7hpawhma9h9a7h49sgv9shc9bh48rh987hs8bi582i17viq7jj47zk380kd7ukv86kd8yki97ke9mk69mjua4js9ujc9qiyaei8atiabahzb9"
    s = s & vbLf
    s = s & "Aksaray|e0agdr9ydw9je499eb9oeh9oeu97eo90ew8mes8bf583fq8qfr95g29ag29zf8ale4aoe0ag"
    s = s & vbLf
    s = s & "Bingöl|r69aqx8wrb8lr186r67pqz7kqj7vqj7br176r06zr86trn6srq70sh6wsr72sk77t37usu7yss8mse8xri8zrb9br69a"
    s = s & vbLf
    s = s & "Şanlıurfa|p5dpoddpnnd7n0dcmjchmwbznibwo8c2o0bvo6bxo5blonbfoybjotbbozb6orayoxaqouagpgakq0b0qcauqdbkr7d4qddip5dp"
    s = s & vbLf
    s = s & "Uşak|6o9j5j9i5c985h8k72817k837n8g7f8u6z986v9m6o9j"
    s = s & vbLf
    s = s & "Hatay|jbfvj3fmiwfniyfaimetjhe0jgdjj0d7j7d1jvd6kcdik4efkeeujsf0jrfijffkjbfv"
    s = s & vbLf
    s = s & "Kastamonu|ey3of037ee37e73ddg2udh2jdw2ado1vd61ude1nd717ea0vfr11fy1cfw1ngi1rg621g72jfq2xfv3mey3o"
    s = s & vbLf
    s = s & "Bilecik|7o677g647e567n4t7o4f7x477z4g8b4m8r4m94558d5u805v7v607x697o67"
    s = s & vbLf
    s = s & "Samsun|iu3oi43gi439hn3bh835h02uhf2fhs2ui22khz2ai61viz1njp2sk12rk82hkp2ll531kv34kl3ijs3mjn3kjq3fje3dj53qiu3o"
    s = s & vbLf
    s = s & "Trabzon|qp4aqg40qa49q43wpt4bpc42os3mos35pd31pq3bqk3hqy39ra3vr84aqp4a"
    s = s & vbLf
    s = s & "Kars|v85eub4qux4jv44bv43svn3qvq35wa30wj2mx12yx83gwx43x84twn4xwf57vf5hv85e"
    s = s & vbLf
    s = s & "Diyarbakır|qlbnqebkqeavq0azpcakpgadp7abp89zp0a4p29wpa9qps9vqe9mqf9erb9drj91sf8zsx8mt797sw9ht0a1skarsqb0scb7s0b1rvbeqlbn"
    s = s & vbLf
    s = s & "Sakarya|8v4q804e7y428i3s8n3c8k2x8t2o9v309v349l3f9l3q9q3u9l4a954c914q8v4q"
    s = s & vbLf
    s = s & "Kocaeli|7q407h3w7041733s7z3l6w3h71327g327x2p8r2n8j2v8m3a8h3r7w427q40"
    s = s & vbLf
    s = s & "Niğde|g0c5fvbug0b7fbakg3a1g19pgc9vh29uh5a7hnadhob5hhbdgwbfgtc0g2c9g0c5"
    s = s & vbLf
    s = s & "Kütahya|7n887l82727z5z8b5s7l5c7h59715u6s5z6a6f6c6u5m7e5q7f65896b8i6r8e718l7f897m83827o8e7n88"
    s = s & vbLf
    s = s & "Muğla|5re45pdl5idl5pdc5dd655di55dc4gcs4ccx41cs42d23kdg3rd93jd63pcy2zcx2vd32ed32vcv3ocx3ocl49ce2cc727cd25c12fbx2mc52xbs2ibh2nb03cba46b64sbc54bz5lc95ocq5xcy64cx68cn6ccq67cy6qcp6yct6odh60dy5ye75re4"
    s = s & vbLf
    s = s & "Ağrı|vq7uvi76v16ov968ur5rwf58wt5dws5syt5qyo6kxp6oxi72ws6owc6xwj73w37uvq7u"
    s = s & vbLf
    s = s & "Nevşehir|gh9ug29ng299fs93fo8oge83go7kge7jgi79gz7jh882h38rhb9agr9vgh9u"
    s = s & vbLf
    s = s & "Adıyaman|n1bymfbqm8btltbim7atmjaxn4asn1adnia4ojakp3a1pba2p3agorajouaqoib7odb9o1awo9bfntbmnvb5nsbcnjb5n7bfnhbtn1by"
    s = s & vbLf
    s = s & "Kırklareli|3b1y2i1r2y003j033t0g4r0g4k0q4v1c3w1l3p213b1y"
    s = s & vbLf
    s = s & "Kilis|l3dvl3dokfdgkxcylmdplrdmm1drlvdxl3dv"
    s = s & vbLf
    s = s & "Yalova|5x425t3y673s763p6x406a3z64465x42"
    s = s & vbLf
    s = s & "İzmir|2ha62e9w1o9m1i98139g12990m8z148s0u8710821c8h188p1c8y1d8q1j8q1j8w2d8s1u8n1m7z1x821y7u297p1s7f20781s6x2i6i2w6m327j2f7p297w2h8h3b8x3i993n9040924q9m4n9t4d9q489z3ba2319v2ha6"
    s = s & vbLf
    s = s & "Ardahan|v43muk35v329uv1vv31ivd1jvd1rw225w72gwm2ewa2xvp33vl3ov43m"
    s = s & vbLf
    s = s & "Giresun|ob5kn557n14bmu4amp40mw3hno3jor37ot3ro54iop4uoe52od5fok5kob5k"
    s = s & vbLf
    s = s & "Eskişehir|aw7sae7naa79a5789e7m8v7k8g718j6q8a6a7z687w5z8p5m8s569g529o5jai5hb25mbg61b868bl6ubo7eb37taw7s"
    s = s & vbLf
    s = s & "Karaman|caefc7dmd0d5cococxc6d6c6dmbqe1bxe7bleobgexc3f8c8f6csetd1eicydnd7didfd4dcd7drdle3caef"
    s = s & vbLf
    s = s & "Adana|hre3h0dohgdhhdczh1cvh4chgoc5gwbwgxbghnb8ibbcibaqizafjh9rjva4jnb5jjbbj6bdircciqcpj5cmj4d0ipdliedoibe0hre3"
    s = s & vbLf
    s = s & "Antalya|c1eybce0a0d98td18id985em85eg7ped6peo5wea62dy6pdi76cb7vby8ec790c897c09zbvadc4atc1b8coc6dkcef2c1ey"
    s = s & vbLf
    s = s & "Batman|swbfsmatt2a2sy9ith90tn91tt9qtoa5t7agtxaotxb0u9b2tibkswbf"
    s = s & vbLf
    s = s & "Malatya|maasm3almfaam99tlf9gm08slx85mb8amg80nd7tny7wo285nw8bo38qnr8onh9ao99mof9joo9rox9pp29uoya6ofainia2n0abn5almwatmaas"
    s = s & vbLf
    s = s & "Kahramanmaraş|l1ckkvc8kfcik5c4jkc7jlbkjgbijqb3jsadk79okg9nkf9elj98le9im69tmea9m4aim5axlqbim2bom4bzl1ck"
    s = s & vbLf
    s = s & "Tokat|j05tiw5jib5khz58i053ij4wir4mjf4pjo4iji4cjz4eju40k03tjv3nk83lkn40l943le4fm14hm04xlp5dl355kg58k65uj05t"
    s = s & vbLf
    MapData_tr = Left$(s, Len(s) - 1)
End Function

Private Function MapData_world() As String
    Dim s As String
    s = s & "1295|528"
    s = s & vbLf
    s = s & "Fiji|zsaozpaqzsao"
    s = s & vbLf
    s = s & "Tanzanya/United Republic of Tanzania|l18xll9blp9xlm9zl4a1l19tkq9pkl9iko8yl18x"
    s = s & vbLf
    s = s & "Batı Sahara/Western Sahara|go5wgo63gc63g96kfu6mg26kge5zgo5w"
    s = s & vbLf
    s = s & "Kanada/Canada|503n4j3h48334a2x3q2j3i2m352h351h3m1k4h1e6g1q6i1l6q1k771p7l1l7r1q7y1j7p1f7u18821b8b1m8k1l8n1q8u1g941h991j991r8t1t7x2e7w2m852t963096379e3f9j3a9f329r2v9j2m9o2i9l29a128ag2eah2man2oaz2gb92wbp32bv3cbf3jas3jab3wax3naz3yba3zbe3vbg3zaw48at45az42ap42an3vai3ta9439x43954f95418j3q7v3m503n,8k0z7n0q9a0u9c0y8k0z,bw3fbr3kc43nc53wc13sbw3vbi3tbp3hbw3f,901y9e248n248s1w901y,9i17aj1eaq1jaj1lb91sb11zam1uay25aj24at2a9x209m229m1ya01xa51qa31n9i1f8i1e8c178s118t1695129b189i17,7x108b117t187r137x10,500t5p0n5l0r500t,550z5r134z1c4p194w124t0z550z,6j0u6r0t6p0x630z5x0y650w5j0w5s0r6f0v6a0r6d0q6j0u,6o146w1c791g731l5z1l5k1g631e5d1a5s136c156i1a6h146o14,7b1677137b117m127j147p167i1b73167b16,7i0q7j0x730v7i0q,7r0c84098s0g830k7r0c,87079g02b9049p0g9v0j9c0s8f0r8l0p8j0m8w0n8l0k8v0g8o0d970c8707"
    s = s & vbLf
    s = s & "ABD/United States of America|503n7v3m8j3q9541944f9x43a943ai3tan3vaq43ae48af4f9u4n9t4w9r4p9p4s9u52995i9d66905o8q5m8f5n8f5r7w5q7n5w7l63795q6y5q6o5h5l5e58564u4k4t3r513v503n,351h352h3i2m3q2j4a2x48313v2p3a2j2j2e222l262d1d2x0p321c2t1i2m102n0y2i0o2g0m2a152315200p210e1w111v0l1k1k1b351h"
    s = s & vbLf
    s = s & "Kazakistan/Kazakhstan|qi3nqa3vq33uq041pr43ps4dp649ol4joe4ho747nx48nk40na43na4hmy4fmq44n042n03wml3xmb3qmf3imj3kmr3dnu3hnp3cnw38nv34on2zp336pf33pr3gq33gqi3n"
    s = s & vbLf
    s = s & "Özbekistan/Uzbekistan|na4hna43nk40nx48o747ok4jou4dos4gp14ioi4noi4wnk4bna4h"
    s = s & vbLf
    s = s & "Papua Yeni Gine/Papua New Guinea|vz93wo9gwm9lwz9ywp9wwd9mw09svz93"
    s = s & vbLf
    s = s & "Endonezya/Indonesia|vz93w09svn9pvr9lvo9ev699v294v992ux8xva8wvf96vm90vz93,tm8etk8htq8qtm8qtg99su94sp8sss8msv8qt78ptf8dtm8e,u58qud8nua8stu8vty8zu68wu091u69eu09bty93tt9ftq94tt8ttx8ou58q,so9ite9psg9lsc9jsf9gso9i,s98xsf95se9gsa9grb89rj89s98x"
    s = s & vbLf
    s = s & "Arjantin/Argentina|akedaxelakemaked,boc0blcgbrcpbicwb7cxb5d5axd5b3dbapdmavdtaie6ameca8eba2e0aadja7daalbeasb4azb8b5b5bobhblbobvbpc1bic3boboc0"
    s = s & vbLf
    s = s & "Şili/Chile|akedakemaqemameo9yeeabejaked,agaoaqb9adc4afcfa7daaadja2e0a8ebakeca9ei9wec9udya0dr9udqa5da9zdda2cqa9c8agao"
    s = s & vbLf
    s = s & "Kongo - Kinşasa/Democratic Republic of the Congo|kk9akq9pki9qkha2kma8kca1ju9zjs9ljd9oj89git9fj797jk8ajv8ek789km8ckr8lkm8rkk9a"
    s = s & vbLf
    s = s & "Somali/Somalia|lt90lr8jm68aml7tml7mmt7kmj89lt90"
    s = s & vbLf
    s = s & "Kenya|ll9bl18xl58ml28dl688lh8glu8elr8jlt90ll9b"
    s = s & vbLf
    s = s & "Sudan|k37yjt7ik076k46ilc6ili6xlc71l17wkx7jks7sk57qk37y"
    s = s & vbLf
    s = s & "Çad/Chad|k06rk076jt7ijx7nj581iy7bj76oj36fj76dk06r"
    s = s & vbLf
    s = s & "Haiti|a86ra86x9y6wa66va36qa86r"
    s = s & vbLf
    s = s & "Dominik Cumhuriyeti/Dominican Republic|a86xa96qal6va86x"
    s = s & vbLf
    s = s & "Rusya/Russian Federation|r60arl0brt0frs0ir40gqw0dr60a,s30hsb0krq0ms30h,vr0swe0vvs0yvl0wvr0s,n112nu0som0rnk0zn817ng1dmu1an112,w636wd3ow73mw93yw33zw237w636,uy4duz43v642vd3puz3sud38ty37tm3mt93jso3mro3cri3lr03hqi3nq33gpr3gpf33p336on2znv34nw38np3cnu3hmr3dmj3kmf3imb3qml3xmc44mj4fmf4hlb42ll3vlh3tln3slo3lkt3cks38kx37kq2zkd2rkk2ikg2gks27kn24kj1rkn1pki1jkv1glp1ols1slo1ukz1tld23ld1ylm21lv1tm21vm01lmb1mmb1sn21knp1mnt1knr1gol1non1lof1ioe1coq14p017ox1ap41mov1uoz1up91op11ap715pd1bpc19pi17pw19pt12s90nt90usr10uk12v01dv319vv1avt17vx15xu1cy11izu1izz1kzz22zz1vzz1zzp20zw29zc2byz2iya2iy52oy92ry531xm3gxi2uye28xy2gxv2bxl2cxc2jxf2lw42lve32w138vw3qvd49uy4d,kz3zlb41l145kw41kz3z"
    s = s & vbLf
    s = s & "Bahamalar/Bahamas|9l669n6b9l66"
    s = s & vbLf
    s = s & "Falkland Adaları/Falkland Islands (Malvinas)|bbeaboe9bbea"
    s = s & vbLf
    s = s & "Norveç/Norway|j40fjs0ij70qin0fj40f,kr1hki1jke1fk31ljf1liv22iu2hip2mi52ni32ajj1gkg1bks1ekn1fkr1h"
    s = s & vbLf
    s = s & "Grönland/Greenland|cs04et00fg03ed06gb09fj0dfr0dfk0jfo0pfd0rfj0tfg0wfl0zf613fa17f117fc1dey1aev1ffa1fdi1xd728d52hd02icn2eca24c21qcd1gbz1hc01dcb1ebv19bz16bl0vak0taa0par0oa30lav0gam0db607d008cs04"
    s = s & vbLf
    s = s & "Fransız Güney Toprakları/French Southern Territories|omdyore2ole2omdy"
    s = s & vbLf
    s = s & "Timor-Leste|uc9rul9puc9r"
    s = s & vbLf
    s = s & "Güney Afrika/South Africa|j9bujmbtjmbfjsbnjybhk7biklb5krb6kubekpbnkxbnkgcajmchjgcfj9bu"
    s = s & vbLf
    s = s & "Lesoto/Lesotho|kjbvkgc1kcbzkjbv"
    s = s & vbLf
    s = s & "Meksika/Mexico|5l5e6o5h6y5q765o7g617n637k6g7r6u886u8c6m8o6k8l6w896y8b748774857a7z757p766z6w605j5u5h5u5n6e6d6b6f5t5w5w5t5l5e"
    s = s & vbLf
    s = s & "Uruguay|boc0c2c7c2cgblceboc0"
    s = s & vbLf
    s = s & "Brezilya/Brazil|c4cdc2c7boc0c3bkbvb6bnb5bmajbfajbeaaawa1aw9uad9zad9ta79wa09ma49daf9aaf8nao8mav8qb38lay8ebd8abj8oc68lcb8dcf8ucz8zd094dh94dx9de19ldma7deb5cpbgckbuc4cd"
    s = s & vbLf
    s = s & "Bolivya/Bolivia|ag9zaw9uawa1beaabfajbmajbnaxb9awb6b6asb4anb8agaoaka5ag9z"
    s = s & vbLf
    s = s & "Peru|af9aa49da09ma79wad9tad9zaka5ajakadar9tad999b9d969c9a9j9b9w8ua392af94af9a"
    s = s & vbLf
    s = s & "Kolombiya/Colombia|aq8paf8naf9aaf94a3929w8u9n8s9i8n9o8f9n7xaa7ia37va783ap86aq8p"
    s = s & vbLf
    s = s & "Panama|9o7w9m829h7v9b82937z937t9o7w"
    s = s & vbLf
    s = s & "Kosta Rika/Costa Rica|957t937y8s7o907o957t"
    s = s & vbLf
    s = s & "Nikaragua/Nicaragua|907o8m7g9278907o"
    s = s & vbLf
    s = s & "Honduras|92788n7g8f7b8l759278"
    s = s & vbLf
    s = s & "El Salvador|8f7b8l7f8d7d8f7b"
    s = s & vbLf
    s = s & "Guatemala|857a87748b74896y8g6y8g758k768f7b857a"
    s = s & vbLf
    s = s & "Belize|8g6y8k6w8h758g6y"
    s = s & vbLf
    s = s & "Venezuela|bd8aay8eb38las8ran8jap86a783a47qaa7laa7vaa7oaf7jal7pb97pb77sbg7yba87bd8a"
    s = s & vbLf
    s = s & "Guyana|bs8mbh8nbg8aba87bg7ybq87bn8ebs8m"
    s = s & vbLf
    s = s & "Surinam/Suriname|c08lbs8mbo8hbq87c288c08l"
    s = s & vbLf
    s = s & "Fransa/France|ca8ec68lc08lc288ca8e,i73mie3ni73wic48hr4dhd49hg3zh33phe3phd3khu3fi73m"
    s = s & vbLf
    s = s & "Ekvador/Ecuador|9v8u9j9b9c9a9e8q9i8o9v8u"
    s = s & vbLf
    s = s & "Porto Riko/Puerto Rico|as6vap6xas6v"
    s = s & vbLf
    s = s & "Jamaika/Jamaica|9n6v9s6x9n6v"
    s = s & vbLf
    s = s & "Küba/Cuba|966d9z6o9m6q9p6o9j6j976f8w6i966d"
    s = s & vbLf
    s = s & "Zimbabve/Zimbabwe|krb6kgb3k5apkcapkoagkxalkxaykrb6"
    s = s & vbLf
    s = s & "Botsvana/Botswana|klb5k7bijybhjsbnjmbfjpark5apklb5"
    s = s & vbLf
    s = s & "Namibya/Namibia|jmbfjmbtj9buisank5aojparjmbf"
    s = s & vbLf
    s = s & "Senegal|fv7efs79g372ge7ifv7ig57efv7e"
    s = s & vbLf
    s = s & "Mali|ge7igd77h077gx67i06thy76h67egy7rgr7rgn7jge7i"
    s = s & vbLf
    s = s & "Moritanya/Mauritania|fu6mg96kgc63go63go5xh267gx67h077gc7ag372fw74fu6m"
    s = s & vbLf
    s = s & "Benin|hu86hn7qhv7jhy7phu86"
    s = s & vbLf
    s = s & "Nijer/Niger|j36fj76oiy7bj17iix7eii7hi47di07ehy7lho7hhm79hy76i06tit6cj36f"
    s = s & vbLf
    s = s & "Nijerya/Nigeria|hu86i07dii7hix7ej27kis83ii85ig8bi68di086hu86"
    s = s & vbLf
    s = s & "Kamerun/Cameroon|j27hj57rj07tj580j28bj78nik8lih89is83j27h"
    s = s & vbLf
    s = s & "Togo|ho7oho87hk7pho7o"
    s = s & vbLf
    s = s & "Gana/Ghana|hk7oho87ha8aha7ohk7o"
    s = s & vbLf
    s = s & "Fildişi Sahili/Cote d'Ivoire|gr7rha7tha8ags8dgr7r"
    s = s & vbLf
    s = s & "Gine/Guinea|g67ign7jgq80gi7ygf7rg87wg17ng67i"
    s = s & vbLf
    s = s & "Gine-Bissau/Guinea-Bissau|fv7ig67lg17nfv7i"
    s = s & vbLf
    s = s & "Liberya/Liberia|gp80gs8dge84gj7xgp80"
    s = s & vbLf
    s = s & "Sierra Leone|g87wgf7rgj7xge84g87w"
    s = s & vbLf
    s = s & "Burkina Faso|h07qh57fhg79hm79hs7hho7oha7oha7th07q"
    s = s & vbLf
    s = s & "Orta Afrika Cumhuriyeti/Central African Republic|kd8ajv8ejk8aj78lj289j581jx7njz7vkd8a"
    s = s & vbLf
    s = s & "Kongo - Brazavil/Republic of the Congo|jg8gj797j29cis9cir94j093j28yix8lj78njb8fjg8g"
    s = s & vbLf
    s = s & "Gabon|iq8lj18pj28yip98ih8yiq8l"
    s = s & vbLf
    s = s & "Ekvator Ginesi/Equatorial Guinea|ik8liq8liq8pij8qik8l"
    s = s & vbLf
    s = s & "Zambiya/Zambia|kq9pkz9ukzaaknadkcapjyaojtaijta6k1a6k09zkma8kha2kh9skq9p"
    s = s & vbLf
    s = s & "Malavi/Malawi|kx9sl39wl8adl5all3adkxa9kx9s"
    s = s & vbLf
    s = s & "Mozambik/Mozambique|l4a1lp9xlqadl4awl7bdkubnkrb6kxaykxalknadkzaal5all8adl4a1"
    s = s & vbLf
    s = s & "Svaziland/Eswatini|kubnkpbnkrbjkubn"
    s = s & vbLf
    s = s & "Angola|iu9hj89gjd9ojs9lju9zk1a0k1a6jta6jtaijyaoisaniza0iu9h"
    s = s & vbLf
    s = s & "Burundi|kp93kk9akj94kp93"
    s = s & vbLf
    s = s & "İsrail/Israel|l85dl55pl35jl85d"
    s = s & vbLf
    s = s & "Lübnan/Lebanon|l85blb56l85b"
    s = s & vbLf
    s = s & "Madagaskar/Madagascar|mna5mqahmebgm8bim0b8m2anmna5"
    s = s & vbLf
    s = s & "Filistin Bölgeleri/State of Palestine|l75il65el75i"
    s = s & vbLf
    s = s & "Gambiya/Republic of The Gambia|fv7eg57efv7e"
    s = s & vbLf
    s = s & "Tunus/Tunisia|ij5mic58ij4wip4xim57ir5cij5m"
    s = s & vbLf
    s = s & "Cezayir/Algeria|go5xgo5shg5fhc54hg52if4xic58ik5qij62it6chw6tgo5x"
    s = s & vbLf
    s = s & "Ürdün/Jordan|l75elj5bll5fld5ilg5ml95rl55pl75e"
    s = s & vbLf
    s = s & "Birleşik Arap Emirlikleri/United Arab Emirates|mu69n36anb64n76gmw6emu69"
    s = s & vbLf
    s = s & "Katar/Qatar|mr67mt62mr67"
    s = s & vbLf
    s = s & "Kuveyt/Kuwait|mh5omj5tmc5rmh5o"
    s = s & vbLf
    s = s & "Irak/Iraq|ll5flj5blr57ls4zm54wma52m858mj5om55rll5f"
    s = s & vbLf
    s = s & "Umman/Oman|n86fnc67np6hnh6tn072mw6tn76pn86f"
    s = s & vbLf
    s = s & "Vanuatu|ymahymadymah"
    s = s & vbLf
    s = s & "Kamboçya/Cambodia|s27js47bsk7bsg7os57ps27j"
    s = s & vbLf
    s = s & "Tayland/Thailand|sc7bs47bs27jrt7erq7us086rx88rm7yrr7krj6vrt6orx6srw6zs46wsa6zsc7b"
    s = s & vbLf
    s = s & "Laos/Lao People's Democratic Republic|sk7bsc7bs76wrw6zrx6srt6orz6lrz6hs96ns76ssj75sk7b"
    s = s & vbLf
    s = s & "Myanmar (Burma)/Myanmar|rt6orj6vrr7krn7sri71r775r86wr06krb61rl5uro63rk6brx6irt6o"
    s = s & vbLf
    s = s & "Vietnam|s87qsk7jsk78s06gsc6dsm6ksd6tsp77sq7lsb7xs87q"
    s = s & vbLf
    s = s & "Kuzey Kore/North Korea|ux4dum4nuo4sub4tud4jux4d"
    s = s & vbLf
    s = s & "Güney Kore/South Korea|uh4uup4rus54ui57uh4u"
    s = s & vbLf
    s = s & "Moğolistan/Mongolia|qj3mr03hri3lro3cso3mti3kte3stt3vt042sv4bsb4grf4brb46qv42qv3vqj3m"
    s = s & vbLf
    s = s & "Hindistan/India|rj5ur26iqw6cr067qm61qo6jqh6kps75pq7qpi7zp375p06kos6moj6bou69oo5zox5vp95fp457pj53pm5ipv5npr5sq35yql61qn5vqr60qz60qy5wre5qrj5u"
    s = s & vbLf
    s = s & "Bangladeş/Bangladesh|r26ir06nqx6fqo6iqm61r067qw6cr26i"
    s = s & vbLf
    s = s & "Butan/Bhutan|qy5wqz60qn5zqs5uqy5w"
    s = s & vbLf
    s = s & "Nepal|ql5wqh61pr5spw5mql5w"
    s = s & vbLf
    s = s & "Pakistan|pj53p457p95fox5voo5zou69oj6bod65nv66o160ns5ood5oof5joo5gox4zp94wpj53"
    s = s & vbLf
    s = s & "Afganistan/Afghanistan|od4won4wot4rox4yp94wov50oo5gof5jod5ons5onw5lnr5cnu52od4w"
    s = s & vbLf
    s = s & "Tacikistan/Tajikistan|oi4woi4not4ioo4np44op84vox4yot4roi4w"
    s = s & vbLf
    s = s & "Kırgızistan/Kyrgyzstan|ou4dp649ps4dox4ooo4np14ios4gou4d"
    s = s & vbLf
    s = s & "Türkmenistan/Turkmenistan|my4fnf4hnk4bod4wnx54nf4tn34wmy4ln64imy4f"
    s = s & vbLf
    s = s & "İran/Islamic Republic of Iran|mj5om858ma52m34omh4nmm4vmx4ynf4tnt4znr5cnw5lns5oo160nv66ng64ne5zn160mp5nmj5o"
    s = s & vbLf
    s = s & "Suriye/Syrian Arab Republic|l85dlc4ylw4wlr57l85d"
    s = s & vbLf
    s = s & "Ermenistan/Armenia|mc4qm14hm84jmc4q"
    s = s & vbLf
    s = s & "İsveç/Sweden|ip2miv2dis26ja1njo1jjz1ok01vje27jb2dji2hj72wiw2zip2m"
    s = s & vbLf
    s = s & "Beyaz Rusya/Belarus|kg2wkq2zkx37ks38kt3cjz3ejz35kg2w"
    s = s & vbLf
    s = s & "Ukrayna/Ukraine|kt3clo3lln3sl540kt3wki41kn3xki3rju3qk03ijz3ekt3c"
    s = s & vbLf
    s = s & "Polonya/Poland|jz35k13hjw3nj83ij038jd31jz35"
    s = s & vbLf
    s = s & "Avusturya/Austria|jb3rj23xij3viw3tiy3ojb3r"
    s = s & vbLf
    s = s & "Macaristan/Hungary|ju3qjq3yjg40j83wjb3rju3q"
    s = s & vbLf
    s = s & "Moldova/Moldova, Republic of|ka3qki3rkn3xkg41ka3q"
    s = s & vbLf
    s = s & "Romanya/Romania|kg41kl42ki48jx47jn3yjy3rka3qkg41"
    s = s & vbLf
    s = s & "Litvanya/Lithuania|ka2yjz35jq2xka2y"
    s = s & vbLf
    s = s & "Letonya/Latvia|kd2rkg2wka2yjq2xjv2qkd2r"
    s = s & vbLf
    s = s & "Estonya/Estonia|kf2kkd2rk22qjy2lkf2k"
    s = s & vbLf
    s = s & "Almanya/Germany|j035j43fit3jiy3oiw3tic3tie3ni73jib36il31j035"
    s = s & vbLf
    s = s & "Bulgaristan/Bulgaria|jw46ki48kf4ejx4hjw46"
    s = s & vbLf
    s = s & "Yunanistan/Greece|jx4hka4gjw4lk14ujv4zjn4njx4h"
    s = s & vbLf
    s = s & "Türkiye|m54wkm50ke4yk94ol04eli4ilx4gm54nm54w"
    s = s & vbLf
    s = s & "Arnavutluk/Albania|jq4ijn4njk4ljl4bjq4i"
    s = s & vbLf
    s = s & "Hırvatistan/Croatia|j93xjk42j643jg4ciz42j93x"
    s = s & vbLf
    s = s & "İsviçre/Switzerland|ik3til3yi73yi93tik3t"
    s = s & vbLf
    s = s & "Belçika/Belgium|i73hi53lhu3fi73h"
    s = s & vbLf
    s = s & "Hollanda/Netherlands|ia36i73hhx3fia36"
    s = s & vbLf
    s = s & "Portekiz/Portugal|gn4egx4ggr4ygl4qgn4e"
    s = s & vbLf
    s = s & "İspanya/Spain|gt4xgx4ggn4egm4ahv4chc4yh151gt4x"
    s = s & vbLf
    s = s & "İrlanda/Ireland|gy35gv3bgk3dgl35gt30gy35"
    s = s & vbLf
    s = s & "Yeni Kaledonya/New Caledonia|yjb1ycayyjb1"
    s = s & vbLf
    s = s & "Solomon Adaları/Solomon Islands|xw9oxr9mxw9o"
    s = s & vbLf
    s = s & "Yeni Zelanda/New Zealand|zod1zfd6zhd3zcczzfcrz8cgzkcszucszod1,yxdfz8d3zed6zadgywdqyldnyxdf"
    s = s & vbLf
    s = s & "Avustralya/Australia|wod4wpddwidfwdd4wod4,uhc8tncitccftfc8t6bkt9blt7b7txawufabuuaev4a0vja2vfaevxapw59ywjatwzb6xabswxcrwjcxwectw9cxvycuvpcgvkcjvocavhcivbc9v0c5uhc8"
    s = s & vbLf
    s = s & "Sri Lanka|px81ps87pr7spx81"
    s = s & vbLf
    s = s & "Çin/People's Republic of China|ps4dpr43qj3mqv3vqv42rb46rf4bsb4gsr4ct047t042tt3wte3ru237ug39um3luz3svd3pv642uz43ux4dty4qu04itl4qtt4wu34vtr55u15hu05utp68sv6osc6drz6hrz6lrq6hro6ark6bro5xre5qqn5ypm5ipn57p44ops4d"
    s = s & vbLf
    s = s & "Tayvan/Taiwan, Province of China|u169tx6itv6cu065u169"
    s = s & vbLf
    s = s & "İtalya/Italy|in3viz3xj040iu41iv46jg4kja4kj84tj54lim47ia45ia3zin3v"
    s = s & vbLf
    s = s & "Danimarka/Denmark|il31ig31ie2vin2qil31"
    s = s & vbLf
    s = s & "Birleşik Krallık/United Kingdom|h937gy2uh22nh92nh52rhd2qh92xhr39hm3hh13kh83eh13ch53bh436h937"
    s = s & vbLf
    s = s & "İzlanda/Iceland|g31tg61yfo24f923fc21f41zfb1xf31wg31t"
    s = s & vbLf
    s = s & "Azerbaycan/Azerbaijan|mb4fmq4lmk4sm84mm64hmb4f"
    s = s & vbLf
    s = s & "Gürcistan/Georgia|ln49m84cmc4hlt4gln49"
    s = s & vbLf
    s = s & "Filipinler/Philippines|ui7xue88u780u182ue7sui7x,u36wu07bu97du97itw7dtu77tx6vu36w"
    s = s & vbLf
    s = s & "Malezya/Malaysia|rt85s388s88ory8jrt85,tm8etf8dta8ost8otd8dti83tr89tm8e"
    s = s & vbLf
    s = s & "Brunei/Brunei Darussalam|td89ta8etd89"
    s = s & vbLf
    s = s & "Slovenya/Slovenia|iz3xj93xj541iz41iz3x"
    s = s & vbLf
    s = s & "Finlandiya/Finland|ki1jkr29kg2gjx2ijr2fjs26k61yjz1tjz1ojo1jk31lke1fki1j"
    s = s & vbLf
    s = s & "Slovakya/Slovakia|jv3nje3sjb3pjh3mjv3n"
    s = s & vbLf
    s = s & "Çek Cumhuriyeti/Czech Republic|j43fji3mj13pit3jj43f"
    s = s & vbLf
    s = s & "Eritre/Eritrea|la7blc71li6xlz7hlo7ala7b"
    s = s & vbLf
    s = s & "Japonya/Japan|w34pvx54vg5ave56uz59v25cuw5iut5bvu4svx4hw14gw34p,wd47wg49w74ew24bvw4gw341wd47"
    s = s & vbLf
    s = s & "Paraguay|bmaybnb5c1bcbvbpblbobobhb6b6b9awbmay"
    s = s & vbLf
    s = s & "Yemen|mw6tn072mw76m07hlx78m06zmd71mw6t"
    s = s & vbLf
    s = s & "Suudi Arabistan/Saudi Arabia|l55qle5old5ill5fm55rmf5rmw6en86fn76pml6vmd71m06zly73l45vl55q"
    s = s & vbLf
    s = s & "N. Cyprus|kx54l452kx54"
    s = s & vbLf
    s = s & "Güney Kıbrıs Rum Kesimi/Cyprus|kx54l255kx54"
    s = s & vbLf
    s = s & "Fas/Morocco|hc54hg5fgo5sgo5yge5zg26kfu6kg362gl5ogp5bgz52hc54"
    s = s & vbLf
    s = s & "Mısır/Egypt|lc6ik46ik55il35jl25wkv5olc6i"
    s = s & vbLf
    s = s & "Libya|k46ik46pk06rj76dj06gim69ij62il5iir5cjj5njp5dk45gk46i"
    s = s & vbLf
    s = s & "Etiyopya/Ethiopia|mg7zm68alm8gla8cky80la7blg79lu7elu7nm17vmg7z"
    s = s & vbLf
    s = s & "Cibuti/Djibouti|lw7im07ily7olu7nlw7i"
    s = s & vbLf
    s = s & "Somaliland|ml7mmg7zlx7plz7mm37qml7m"
    s = s & vbLf
    s = s & "Uganda|l18xkl8ykr8fl38gl18x"
    s = s & vbLf
    s = s & "Ruanda/Rwanda|ko8ykq92kj94ko8y"
    s = s & vbLf
    s = s & "Bosna Hersek/Bosnia and Herzegovina|jh4cj742jk43jh4c"
    s = s & vbLf
    s = s & "Kuzey Makedonya/The Republic of North Macedonia|jv4djx4hjo4hjv4d"
    s = s & vbLf
    s = s & "Sırbistan/Serbia|ji3zjw44jv4cjj48ji3z"
    s = s & vbLf
    s = s & "Karadağ/Montenegro|jm4cjg4cjj48jm4c"
    s = s & vbLf
    s = s & "Kosovo|jo4fjp49jt4bjo4f"
    s = s & vbLf
    s = s & "Trinidad ve Tobago/Trinidad and Tobago|b97pbc7rb97p"
    s = s & vbLf
    s = s & "Güney Sudan/South Sudan|kq8gkf8dk07xk77qkb7tks7skz7jl17wky80l688kq8g"
    s = s & vbLf
    MapData_world = Left$(s, Len(s) - 1)
End Function

Private Function MapData_eu() As String
    Dim s As String
    s = s & "1295|1128"
    s = s & vbLf
    s = s & "Rusya/Russian Federation|oiecmwe9n0dvnqdloidwoiec,zzorzzdfzzpozzoizuoczjohyqnwxjnmxgnpwsmzw7movrm5w5m0wklawakyx1kmx1kfwkkkwlk6wujxxcjvxfjlxbj4xjiewgi5w4hqvqhvv2hkuwh1uhgzufgqukgju8g2tjg3tegat7g9syffthfdtof6tjeyt6ett7ensodxssdpsqdas8d3ryd6rvczrccrr4buqvbmr3bdqxakrba2r89xrt9fra91sv7ft26zsb6esi5us157se4grs3hs92urh29rj1ote0xu91gvo1oxn2ny131y23mxh42wn4aub3ntx3rus4euu5ovx65w05qvo5dw051xa5kxp5dxd4qyk3wz23xzj48zu3nze35zo2mza23zz2dzz3qzz00zzor,u2lju7lbuqljv5m0volyvkm9v0mfubmxu0mqu4mctkm3u5lmu2lj"
    s = s & vbLf
    s = s & "Norveç/Norway|su18rj1orr12r30pqa10q11npj20oz1tob1unq1enf1mn31on028m123lw2kle2kjq5cjx5njq5zj75yiv6riw7xj88cj29dieagi29xh1axgcb4fmaof97rfr77h46hi55lkc2qmn10ns0non0opg00rb00sy0hsa0psu18"
    s = s & vbLf
    s = s & "Fransa/France|fwijg5irgwiwgmjigkk4gfk9g6k6g7keftkvftl9g2l5g8ligdm3g6mcgbn0gln4gjnhg2nzf1nqeao1e8ojdmond1o9cuogbwo2bonqbyn7c1lhb4k5acjtaaj7ayj0btj8boi9c5imddhydjh9dzh2e2hdeaheewi5f6i2fqijfwij,h8oehko3hnothhphh8pbh4oqh8oe"
    s = s & vbLf
    s = s & "İsveç/Sweden|ieagj29dj88ciw7xiv6rj75yjq5zjx5njq5cle2klw2km123n028n31onf1mox2mox3yp44ao74jnp55ns5oly73ll8bly8xmg9elzadlfakl8c0kxctkbcqk0dfjedgj8cnieag"
    s = s & vbLf
    s = s & "Beyaz Rusya/Belarus|rccrrvczryd6s8d3sqdassdpsodxt7ent6ettjeytof6thfdsyfft7g9srgbslgiskgxrwgwrrgorkgupugfpgggoxgpoqfxp2froweppeeppyedq3dwqidmqgd8rccr"
    s = s & vbLf
    s = s & "Ukrayna/Ukraine|t7g9tegatjg3u8g2ukgjufgquhgzuwh1v2hkvqhvw4hqwgi5xjiexbj4xfjlxcjvwujxwlk6wkkkw5kmvskwvbkyuvl9uwlquqlju7lbu2ljt7l8t5kwsol0s2m4rulyrlm3rdlyrqlarpl4sal5rzkcrsk7rtjxqzjdqbjlq6jspmk0pdjtopjpohjwogjno6jfoeiuoiiwoeiiovhsp4hpp6hgoxgppgggqdghrkgurrgorwgwskgxslgisrgbt7g9"
    s = s & vbLf
    s = s & "Polonya/Poland|owepp2froqfxp6hgp4hpovhsoeiioiiwnxiinjinnaikmziqmqifmiikm8i2lui0lthrlghnldhvl3hpl4hgkqhekhh4k9gkk6ftjzfik5f9k0eukdelludwmde1mee9oiecorefowep"
    s = s & vbLf
    s = s & "Avusturya/Austria|lijolgk1l6k1lak8l0kxkjkxkal5j4kuizkjihkpifkvhlkkhok7htk5i3kei5k5imk7izk1j8k2jek8jdjjjkjfjqj1k4jbkmiwl0j5l9j4lij9lijo"
    s = s & vbLf
    s = s & "Macaristan/Hungary|o6jfogjnohjwo6k2nml8n7lemvldmalpluljl3kslak8l6k1lgk1lijolyjzn7jinij9o2jio6jf"
    s = s & vbLf
    s = s & "Moldova/Moldova, Republic of|qjjlqzjdrljortjxrsk7rzkcs8kxsal5s5l7rul6rsl2rpl4rqlardlyrbktqojoqjjl"
    s = s & vbLf
    s = s & "Romanya/Romania|rdlyrlm3rulys2m4s3mcrumiromgrjnhqun2q8napznhomndodmvohmqodmmo7mtnwmknum7njm0n7lenml8o6k2opjppdjtpmk0q6jsqbjlqjjlqojorbktrdly"
    s = s & vbLf
    s = s & "Litvanya/Lithuania|qgd8qidmq3dwpyedpeepoweporefoiecoidwnqdlnmcvo8cmpmclpocrpyctqgd8"
    s = s & vbLf
    s = s & "Letonya/Latvia|qvbmr4burccrqgd8pyctpocrpmclo8cmnmcvnnc8nwbooebeotc1p8c0pbbdprb7qgbmqvbm"
    s = s & vbLf
    s = s & "Estonya/Estonia|r89xrba2qxakr3bdqvbmqgbmprb7pbbdpdaup7ayovanota5ph9xq49sr89x"
    s = s & vbLf
    s = s & "Almanya/Germany|k0euk5f9jzfik6ftk9gkkhh4k9h7k4h3j1huj6igjqj1jkjfjdjjjek8j8k2izk1imk7i5k5i3kehtk5hok7h3jxh0k4gkk4gmjigwiwg5irfwijfthyfsghg3ghg8g5gdewgseugwf1h9elh4dshidwhudshue4idebidemiwegj6e8k0eu"
    s = s & vbLf
    s = s & "Bulgaristan/Bulgaria|ogn1omndpznhq8naqun2rjnhr9nur2ogr8oyqsotq9p3q9pjpspmpfpbp0pjompiokoyobooomnwodnjocn8ogn1"
    s = s & vbLf
    s = s & "Yunanistan/Greece|qcupqauypjv1pjuwowuqp0udpaunq3uoq2utqcup,ompip0pjpfpbpspmq9pjq9p3qipbq8pypnpup0q2pdqkotqpojq9ogqgokqyotrdomrkp6s7p6soopsgouswoiszoqtrodtrnytdnns4n5qznmpyo5poofppompi"
    s = s & vbLf
    s = s & "Türkiye|zzt3zqt9zjt1yxsxxut6x8thwttiwjtcvytkvstevrtwvhu9vatvvhtjv6tmuqtfudtxtlu0t6tksltjshtvs4tzrmtjr2tjqrsoqds7qmrjqar4qvqbroqarwpmsvpqtip6u4oxuzoxwmpux8pqxopsyapcyupbzcpqzeqgzzqxzmr5zss5zosfzzt3,q9p3qsotr8oyrbp9rrpjrnprr1ptqeqjq8pyqipbq9p3"
    s = s & vbLf
    s = s & "Arnavutluk/Albania|nmpyn5qzmrqgmup6mposmyocmzoin4ogncornepqnmpy"
    s = s & vbLf
    s = s & "Hırvatistan/Croatia|lal2luljmalpmhllmrm6mkmhmbmalim6lam6l5mdkzm6kvmilvo2mcoem9ojl0nnkkn0komykfmlkfmak3m6jxmjjsm9jtlxk6lyk9ltknlzkvlblal2"
    s = s & vbLf
    s = s & "İsviçre/Switzerland|hok7hlkki3kqi2l3hul8hgl4hclhh3lih0ldgplngglpg2l5ftl9ftkvg7keg6k6gfk9gkk4h0k4h3jxhok7"
    s = s & vbLf
    s = s & "Lüksemburg/Luxembourg|fthyfwijfqijfmihfohzfthy"
    s = s & vbLf
    s = s & "Belçika/Belgium|fvhdfmihf6i2ewi5eahee2hddzh2f9gsfvhd"
    s = s & vbLf
    s = s & "Hollanda/Netherlands|g9f2gdfdg8g5g3ghfsghfvhdf9gsesgzeegweogof4fefuf1g9f2"
    s = s & vbLf
    s = s & "Portekiz/Portugal|7zp18dop8ip497p19cph93pp8zqx8rqz8zri8us290sb8rsv8st68lte8bt981td82s57us37prr7rr77yqv84q07zp1"
    s = s & vbLf
    s = s & "İspanya/Spain|8st68rsv90sb8us28zri8rqz8zqx93pp9cph97p18ip48dop7zp17zof7so28ingaenqbonqbwo2cuogd1o9dmone8oje9p1drpmd3pscjr9cqrrcfs5cbspbxsvbktjaetj9vu59mu39ata8st6"
    s = s & vbLf
    s = s & "İrlanda/Ireland|9geq9jfc95g487gm7hgi7wfl7meq8qdn8ue48qek92ek9geq"
    s = s & vbLf
    s = s & "İtalya/Italy|i3kqifkvihkpizkjj4kujul2jslhjxlvjilqj3m1j1mpj8n5jpnljzoakjozkyozl3p6kxpcm8qdm7qulwqflgqal8qullr6ljrmlbrol1sekushl2rkkpqmjrpnjdplihoni5o5hznahamxgjnhgln4gbn0g6mcgdm3g8ligglpgplnh0ldh3lihclhhgl4hul8i2l3i3kq,kcs9krs7kjtkj5sqj7sajtsdkcs9,h7pwhgpmhsq8hprdhgrbh9rmh2rdgxpuh7pw"
    s = s & vbLf
    s = s & "Danimarka/Denmark|hudshidwh4dsgwdbgvcfh4byhkbwi6bfi5bvi0c5i2cdiccii8cui2cqhpddhuds,j4ctj9d8iydxifdgicd3j4ct"
    s = s & vbLf
    s = s & "Birleşik Krallık/United Kingdom|9geq92ek8qek8ue48qdn96dm9qe59geq,b2f5b5enase3a5dya1dpa7dba1d39rdh9qco9hc89nbca2anb3anajbkbnbgbic5b1cxblczc3e3cge8cxfjdjfpdhg9d7gidfgycyhec9hebdhnb4hgashvabhr9yi39ohxafh1awgua2gp9xgcahg3a6fmaaf2b2f5"
    s = s & vbLf
    s = s & "İzlanda/Iceland|543w504g5l514w5p2y6g0t621c5o07591453134u004m0d42153y1y4j2r423e4b493u543w"
    s = s & vbLf
    s = s & "Slovenya/Slovenia|jul2kal5kjkxl0kxl3kslal2kvlbknlzk9ltk6lyjtlxjxlvjslhjul2"
    s = s & vbLf
    s = s & "Finlandiya/Finland|rj1orh29s92urs3hse4gs157si5usb6et26zsv7fra91qc93ok9lo994nr8unv7znm78oc66pw52pu4pp44aox3yox2mnf1mnq1eob1uoz1tpj20q11nqa10r30prr12rj1o"
    s = s & vbLf
    s = s & "Slovakya/Slovakia|oeiuo2jinij9n7jilyjzlijolgjdlkj3lzj0mbiimqifmziqnaiknjinnxiioeiu"
    s = s & vbLf
    s = s & "Çek Cumhuriyeti/Czech Republic|khh4kqhel4hgl3hpldhvlghnlthrlui0m8i2mhiim4iplzj0lkj3lij9kmiwk4jbj6igj1huk4h3k9h7khh4"
    s = s & vbLf
    s = s & "Güney Kıbrıs Rum Kesimi/Cyprus|tpuuu1uuu3uzuauwuduztuvctkv8tguvtpuu"
    s = s & vbLf
    s = s & "Bosna Hersek/Bosnia and Herzegovina|mcoelvo2l8n7kvmikzm6l5mdlam6lim6mrmhmmmvmvn7msnlmenxmcoe"
    s = s & vbLf
    s = s & "Kuzey Makedonya/The Republic of North Macedonia|oboookoyompiofppo5ponmpynepqnbpdnhowoboo"
    s = s & vbLf
    s = s & "Sırbistan/Serbia|mhllmvldn7lenjm0num7nwmko7mtodmmohmqocn8odnjomnwoboonwoqo0odninun7o9monnmsnlmvn7mmmvmrmhmkmhmrm6mhll"
    s = s & vbLf
    s = s & "Karadağ/Montenegro|n4ogmzoimyocmposmrp2m9ojmenxmonnn9o6n4og"
    s = s & vbLf
    s = s & "Kosovo|nep2ncorn4ogninuo0odnwoqnhownep2"
    s = s & vbLf
    MapData_eu = Left$(s, Len(s) - 1)
End Function

Private Function MapData_us() As String
    Dim s As String
    s = s & "1295|684"
    s = s & vbLf
    s = s & "Alabama|odbaoudfoodroqeen5een6ezmvenmsexmnewmrbaodba"
    s = s & vbLf
    s = s & "Alaska|00000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000000"
    s = s & vbLf
    s = s & "Arizona|9s9p9re58ie566d86ecy68ci6cc46lbt6abd67ae6lah6n9p9s9p"
    s = s & vbLf
    s = s & "Arkansas|ltahkvcekwcuj4ctj4ceiuccira3lja3lfahltah"
    s = s & vbLf
    s = s & "California|2y5s2y856ab96lbt68ci6dd14qd74icl3xc93uc037bq2nbp2jb71ra81t9v1f9i1f8t1d8z138w0l860j7h06700d6k0b5s2y5s"
    s = s & vbLf
    s = s & "Colorado|cv6ke46ke59p9s9p9r6kcv6k"
    s = s & vbLf
    s = s & "Connecticut|wz5swx6bwb6cvt6lvx5rwz5s"
    s = s & vbLf
    s = s & "Delaware|uq7ium7suy8kuj8kui7kuq7i"
    s = s & vbLf
    s = s & "District of Columbia|tp8btp85tp8b"
    s = s & vbLf
    s = s & "Florida|oqeeouemqieqqiewqnejqzemruhprsiirkiyr7j0r0igqtigqlhmqhhqq6h7qegvq6h0q3guq8g2plfapcf3okffnyewn6ezn5eeoqee"
    s = s & vbLf
    s = s & "Georgia|pxb9psbiqxcurbdlqzemqnejqlewqieqouemooe6oudfodbapxb9"
    s = s & vbLf
    s = s & "Hawaii|00nu00nr00n800mt00ne00nu"
    s = s & vbLf
    s = s & "Idaho|8i3u8i5s4s5s4v434n3x552y4s2e4s0b5e0b5e145m1j6h256c306s2z7d3x8b3m8i3u"
    s = s & vbLf
    s = s & "Illinois|l85en05en660n78bmx8pmu9cml9emk9nm99jm29plx96lf8rlk89l787l77xks7kkp76l16ml069li5xlj5ol85e"
    s = s & vbLf
    s = s & "Indiana|ov61ov8boh8co48yny8snf93n58ymv93n78bn660ov61"
    s = s & vbLf
    s = s & "Iowa|kw4mkz57lj5slf64l069l16mkr72kk6vi16why68hi58hj4mkw4m"
    s = s & vbLf
    s = s & "Kansas|ib7cil7hig7pir80ir9pe59pe47cib7c"
    s = s & vbLf
    s = s & "Kentucky|q98lq88tqn9apx9wm0a3m99jmk9nmx90nf93ny8so48yoh8cov8bov82p482pk8fq38bq98l"
    s = s & vbLf
    s = s & "Louisiana|kwcul0dgkpdwkmeelteelqeolxf1lqf8m3falufkm9fum5fylqfllkfulafrl5fwkhfbk7fkj7fcjgeaj4dmj4ctkwcu"
    s = s & vbLf
    s = s & "Maine|xg37xy2qy324yl1iys1qz71lzh1tzh2wzp2zzo38zz3lzb3yz73uz341yq3wyo47y74gy34cxn4yxi4qxg37"
    s = s & vbLf
    s = s & "Maryland|ui7kuj8kuy8kuu8wuf8zug8ru58jud7pu37zu48vtq8ktl8ntt88tg82t77osn7os67zs77kui7k"
    s = s & vbLf
    s = s & "Massachusetts|xl54xh5kxr5xy55xy361xf66x85svx5rw257xb59xl54"
    s = s & vbLf
    s = s & "Michigan|ov61nm5znz5gns4jnz3ood3cof3noj39oq35oo2zoy2ups3cps3ypg4hq648qd51pq60ov61,le27mr1imw1kmm21my1ync2anp2boq22oq2apa28pd2mpp2ooy2moy2sof2lnp2wnn2rn53dmt2qlk2ele27"
    s = s & vbLf
    s = s & "Minnesota|kw4mhm4mhm37hd2zhj2shj2eh50bif0bij00iq0hj90ojr0lko12l40wlv13l61dk725k72ljv2vjz33jv3nkr48kw4m"
    s = s & vbLf
    s = s & "Mississippi|mrbamnewlxf1lqeolteekmeekpdwl0dgkvcelfbamrba"
    s = s & vbLf
    s = s & "Missouri|kr72ks7kl77xl787lk89lf8rlx96lx9hm69qm5a1lxa3ltahlfahlja3ira3ir80ig7pil7hi16wkk6vkr72"
    s = s & vbLf
    s = s & "Montana|cw2pcw3g8i3g8i3u8b3m7d3x6s2z6c306h255m1j5e145e0bcw0bcw2p"
    s = s & vbLf
    s = s & "Nebraska|hm5ehy68hz6sib7ce47ce46kcv6kcv50gc50go56h554hm5e"
    s = s & vbLf
    s = s & "Nevada|6n5s6nac6lah67ae6ab92y852y5s6n5s"
    s = s & vbLf
    s = s & "New Hampshire|xl54xb59wi55wt3zx53rx938xg37xl54"
    s = s & vbLf
    s = s & "New Jersey|vl6tvg6zvm71vk7jv485un7ov576uv6wuw6lv66avo6kvl6t"
    s = s & vbLf
    s = s & "New Mexico|dj9pdidmbadmbcdsaadsaae59re59s9pdj9p"
    s = s & vbLf
    s = s & "New York|w257vt6lwo6gwt6lvw6wvn6xvo6kv268ur5ss15ss15ksk56sg4ttr4su84lu642v33fw03fw257"
    s = s & vbLf
    s = s & "North Carolina|ufa2ujadtxahuiajujaqu2b1u7bbu2bjtlbkt5c6ssc6s2bfrdber8b5p6bapjauqlaeqta1ufa2"
    s = s & vbLf
    s = s & "North Dakota|hk2pcw2pcw0bh50bhk2p"
    s = s & vbLf
    s = s & "Ohio|rj6vrc7lqt7xqp88ql84qf8kq98lq38bpk8fp482ov82ov61pq60qb69rj5trj6v"
    s = s & vbLf
    s = s & "Oklahoma|ir9piucciec3hocbhbc3h6c9flbrfebmfea3dja3dj9pir9p"
    s = s & vbLf
    s = s & "Oregon|4u2o552y4n3x4v434s5s085p03550c4d0h2k0z2i172x1j303l2n4u2o"
    s = s & vbLf
    s = s & "Pennsylvania|v66auw6luv6wv576uw7gui7krj7krj5ts15ks15sur5sv66a"
    s = s & vbLf
    s = s & "Rhode Island|xc60x66awx6bwz5sx85sxc60"
    s = s & vbLf
    s = s & "South Carolina|ssc6s9curbdlqxcupsbfqab5r8b5rdbes2bfssc6"
    s = s & vbLf
    s = s & "South Dakota|hk2phd2zhm37hm5eh554go56gc50cv50cw2phk2p"
    s = s & vbLf
    s = s & "Tennessee|pka0qta1qta7pjaup6balfbalxa3mva3mu9ypka0"
    s = s & vbLf
    s = s & "Texas|iuccj4cej4dmjgeaj8ffitfjiofciag2hwgahhg7hngehfgfgyh9h5ibgyiefxhwfqh5ejfddyfadcfzclfhcaenb9dpdidmdia3fea3febmflbrh6c9hbc3hocbiec3iucc"
    s = s & vbLf
    s = s & "Utah|8i5s8i6k9r6k9s9p6n9p6n5s8i5s"
    s = s & vbLf
    s = s & "Vermont|wk57w257w03fx63fx53rwt3zwk57"
    s = s & vbLf
    s = s & "Virginia|uu8wud9muk8yuu8w,ta7wtp8btk8nu890u79nty9nud9rufa2pka0qn9aqt9jrk9ds38gsa8lsw7st881ta7w"
    s = s & vbLf
    s = s & "Washington|4u2o3l2n272z172x142l0e2e0i28000y020s17101f1m1j12170b4s0b4u2o"
    s = s & vbLf
    s = s & "West Virginia|rj6vrj7ks77ks67zt07lta7wt881sw7ssa8ls38gro9bqt9jqb8zq98lrc7lrj6v"
    s = s & vbLf
    s = s & "Wisconsin|n53dmx3tnh39n24bn05el85ekz57kr48jv3njz33ju2zk72lk725l41wl322lk2emt2qn53d"
    s = s & vbLf
    s = s & "Wyoming|cv3gcv6k8i6k8i3gcv3g"
    s = s & vbLf
    MapData_us = Left$(s, Len(s) - 1)
End Function

Private Function MapData_de() As String
    Dim s As String
    s = s & "955|1295"
    s = s & vbLf
    s = s & "Nordrhein-Westfalen|aefsa3fza3g79qgo9fgq96gf8ugk8xgy84h67whj80ho8bhj89ia7qic7tio7kj56sjk6mjs6qjy6mk86ek765ji5mj35cjt4gk54bkh3wkg35kt2yl92nl72rlq24ln1rlt1llm1olu1ilw1el60xl015kk0wki0ok30hk40cjq0mj70giw02ix00ik09im0vi20why0mhz0lhs10h611gn0qfs09fe08f00wew0tem1fez1jet2lel2sea2edv3ed247cw4ycg53by5pch5ycf65cp5xd76add5wdq65dz70dj7edn7ndc7icj73c27gc37nbt83bq8acb8mcd90c99ebv9hc993co92cx9bd293da94dj9jdk9me89yea9veia2eja1etagesa7fqaefs"
    s = s & vbLf
    s = s & "Baden-Württemberg|aqyr9ny58uy88jxw8ay18axq83xl80xq7xxj7cy17jya7zy77uyi7qyd7fyk6wyd6cyn5pyh58yp53ym58yh51yj4txy54wr50w35iv15ots6hsw7mqm7oq07ipx7fpc7vpk80ph7yp786p48aph8tpo8mpu8oq68zpo9hpn9cpd9upc9zp3acp0acoqa6osa0ohahocb0oeb0otbfoobop6bjphbrpcbupsc3prc9phcdpncfr2csrbcorjctrrdcsad9t4dgted3tjcvtdcxu5cgugc7ugbyuvcfw6c9wrcexgc8xlcdy4c8y8c5y3bmy4aqyr"
    s = s & vbLf
    s = s & "Hessen|bvh0bvhdcohycli8cdi5ckisc5iqc4j1bvj2c6jbbvjmbnkfbukhbvkbc6kbc5l3bslhbdlhb1mbalmaalmwaamy9smq9jmx9gmt95mx97nt9jod9bp69hpn8zpo8ypx8lq58tpo8aph86p47yp780ph7vpk7fpc79ot7log7gog77nk6wn75vni5kn55tmu60mw60mg6km565lj68kz6kky6pko6mjs71jb7aje7kj67tio7qic89ia8bhj80ho7whi87h38xgy8ugk96gf9kgqa3g7a3fzaifraxfvb3g4augdaygwaoh4b7hfbeh7b6h3bfgwbmh2bqgubvh0"
    s = s & vbLf
    s = s & "Bremen|7u8k8u8w8y8s919a8v9f899b808q7p8m7n8i7u8k,7u757p6p826r82757y7a7u75"
    s = s & vbLf
    s = s & "Niedersachsen|bb70bg7ebr7mc97gck7od17jdn7ve27ue584f68vfd8qfw98g695gl9cg39zfna4ey9yesa6e7abecateubberbkewbueqc1f4cfewclf5d3eyd9f1dierdpesdvdxdydne4dvecdof2e1fudufzdwg6d3g2d1gacggsc4gsbvh0bpgubmh2bfgwb6h3beh7b7hfaoh3aygwaugdb3g4b0fya7fsagesa1eta2ej9vei9yea9me89jdk94dj93da9bd292cx93co9hc99ebv90c98mcd8acb83bq7nbt7gc373c27icj7ndc7edn70dj65dz5xdp6adc5xd765cp5ycf5pch53by4ycg47cw3ed23hch39c22ic12dbn2lbk2kb83db93iac3w9j3w8e44814e853j7z3e7t3h763q723l6u3z6g6b696p6z6e786g7d6t7n757c72736w74706p7t717n7a7o7w7p797u757y7a8374816r7p6p7m6e7x5j865f8u5p9q5i9x5kar6rbb70"
    s = s & vbLf
    s = s & "Thüringen|ikiej7iijoj9ijjqiokdickii8kshrkvhfljgflng4lcg5l0fwkzfml7fnm4fbm0f8lpevlrejlke3lregm9e5m8e3mfdsmcdplvd5ljcyl4cdksc5l0c6kbbokgbvjmc6jbbvj2c4j1c5iqckiscdi5cli8cohybvhdbsh2cugid4g2dvg6dufze1fueqg0etgufzh4g7hifvhsg7icguibh1ipheiohsj0idj3iliqikie"
    s = s & vbLf
    s = s & "Hamburg|cy7jck7oc97gbz7mbl7jbc77bb70bj71b96wbc6nbh6tc968ck66cj73cy7j"
    s = s & vbLf
    s = s & "Schleswig-Holstein|fn2qft30f830ex2rf92gfn2q,791n7e207922721u791n,7w1q7d1m7t1g7w1q,en53es5cek5ae85je763eq6der6xee6wee75dv7gdr7tcy7jck74ck66c968bh6tbc6nb96wat6pa95p8v578n4r944s964h8z488p4c8k438n3r903g863o7z3h8839823883318s30952p8s258m268k1r881j850s8u0s9o109t18af16as0xat13bi1fbv1cc21obt1tc41uc32cbj2qcf2ncl2scf3fcx2ve43heq36fa35f339f342e64pen53,7c0s840s770v711i720t7f007k027d047h06780g7c0s"
    s = s & vbLf
    s = s & "Rheinland-Pfalz|6mk86okr6jky68kz65lj6km560mg60mw5tmu5kn55vni6wn777nk7gog7log79ox7ipx7oq07mqm6ts761ru56ru4prb4ar645qx4gqc42q048pr44pc36p326pk1gpk1loz1vop1woc1bo50pn60vme19lz1olu1llm1rlt24ln2rlq2nl72yl935kt3wkg4bkh4gk55cjt5mj365ji6ek76mk8"
    s = s & vbLf
    s = s & "Saarland|4er844ri3krc3gri3dr634r22ur12trb2ir91xq11fpw1gpk26pk36p344pc48pr42q04gqc45qx4er8"
    s = s & vbLf
    s = s & "Bayern|hjlhi2lwi1m9ibmjiin6j4nhjbntiwokj8owjnq0k2qgkdqfkpqnlxs6mgs9mssmn2t3n0tumru7miu0m0tzlvuvkavpjxw3koxbkdxwkrxykwy7kpz3k2yok5yek0y5j8ycj1y1ihy3ihxuibxzibyggpyigiyvg3ywg0z6flzffgz9euzfeiyse7yvdpyndjysd9ykd9zecwzuchzzcmzic8zjc9z9buyqbjyrbdyib2ytaqyrbmy4c5y3c8y8cdy3c8xlcexgc9wrcfw6byuvc7ugcgugcxu5cvtdd3tjdgted9t4dcsactrrcorjcsrbcfr2cdpnc9phc3prbtpsbrpcbjphbop6bfoob0otb0oea3oea1omacoqacp09zp39upc9fpc9bp69jod9ao498nc92n596mw9gmt9jmx9smqaamyalmwalmab1mbbdlhbyldcdkscyl4d5ljdmlqdsmbe3mfe5m8egm8e3lweallf8lpfbm0fnm4fml7fwkzg5l0g4lcgflnhjlh"
    s = s & vbLf
    s = s & "Berlin|mibwmvc3mlckmicdm0c8lxcekyc9l4belbbgljb4lrbam2b3mkbomibw"
    s = s & vbLf
    s = s & "Sachsen-Anhalt|kvfxkafojpg0ihg6i6hfi8hzikifidj3hsj0heioh1ipguibg5ibfvhsg7hifzh4etgueqg0e1fudpf6dvecdne4dxdyesdverdpf1dieyd9f5d3ewclf4cfeqc1ewbuerbkeubbecate8aaeqa7ey9yfna4g39zgp9bhia0iea5igb2i5bli9bsifbninbsiedcj0e3jkebjqe6kweuldetl5f6l7fkkvfx"
    s = s & vbLf
    s = s & "Sachsen|kvfxl9gcl8gzlvgtm8h3mxh6nih4o1gcokgfp9g6pmgaqcgrqjhoqcihpsjnpdjhpej5p6j6p9iwozilofiloaiuopj5oljbnhjon4k1mbk4lzkmlrkhlkkqldkpl5l3kql4kklik6lcjtlkjallimmnihm7hjlhhll3iokdijjqjoj9j7iiigidi8hzidgckafokvfx"
    s = s & vbLf
    s = s & "Brandenburg|oq80ov8dom98o09qnya8pgbhpfbvp5c7pactpnd2pkdlpsdtpkekpaeyppfqpmgap9g6okgfo1gcnhh4m8h3lugtl8gzl9gckvfxl7fkl5f6ldetkweujqe6jkebj0e3iedcinbsifbni9bsi5bligb2iea6hia0gp9bfw98fp90gf8zgg8lgn8ghc8ih98ehu85hz7wic7uj18bkp8rl48cld8gli87lt8am185ma7on17bmy71nd7koa7knw8aob8coq80"
    s = s & vbLf
    s = s & "Mecklenburg-Vorpommern|nj4lo757o65hn45mne5enb4yni4znh57nq57nq4wnf4mn94vn74pmx4tn24gmv48n244nj4l,oq80ob8cnw8aoa7knd7kmy71n17bma7om185lt8ali87ld8gl48ckp8rjz8njx8hj28bi57uh98ehc8ign8ggf8ngh8yg38wg191fd8qf68ve584e27udr7tdv7gee75ee6wer6xeq6de763e85jek5aes5cen53ff4ufm56fv53g85dge4rgw47i241i44hi443is3jjc2oji2ukg2xj235iu3hiz3rjd37ju30js37ju33ka3akq2wkz37l13mlj3ulm45lv44m34im34cmr44n14gmu4rnb56n25lnp62oc62o769oc6boq80,lt1xlx28mm2bmd2rmg30mx3cms3nmk3kmr3emh3gmm3am33dlq3nlq3slw3plv3vll3rlo3mlh3ql43ll436lg35l52ylh2pl42flg2dlk2jlr28lp2ils2bly2nm52om72alz2clr23lf2blj1ylc1zle1vlw1rlt1x"
    s = s & vbLf
    MapData_de = Left$(s, Len(s) - 1)
End Function

Private Function MapData_fr() As String
    Dim s As String
    s = s & "1295|1242"
    s = s & vbLf
    s = s & "Martinique|00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz"
    s = s & vbLf
    s = s & "Guyane française|00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz00zz"
    s = s & vbLf
    s = s & "La Réunion|zzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzz"
    s = s & vbLf
    s = s & "Mayotte|zzzzzzzzzzzzzzzzzzzzzzzzzzzzzzzz"
    s = s & vbLf
    s = s & "Guadeloupe|00zz00zz00zz00zz00zz00zz00zz"
    s = s & vbLf
    s = s & "Ain|pkgeq1h3qegsqlh2qxh2regirlgqrhh4r5h9r5hjqthoqpixqdj9prifpdirp3imoliookifo6i4oog7p8g7pkge"
    s = s & vbLf
    s = s & "Aisne|mo3ymw43mx4tmh56mi61m261lh6blq6rlf6wlc76lk7dkz7xkb7dkb74k470k76rjt6ojz6hjt69kb5vk24nkd3yka3sln3nmb3pmc3vmo3y"
    s = s & vbLf
    s = s & "Allier|k0f7kdfkkxfhl1fplffelqg2mbgcmdgulsh6lvi2lli5l1i0kzhrkphujxhnjnh3iwhjilh0i9gui5gdizg2ivfok0f7"
    s = s & vbLf
    s = s & "Alpes-de-Haute-Provence|tkmqtan6tinjtfntsyojtkpft8pesypkszprscpss7q0rsptrcq8r4pzqnq1qbpoq4pqq9pdq1p8q1onq9ofqfokqhoer0oequo1r2o4r5norfnfrunqs5n6sengstnhsxn5tkmq"
    s = s & vbLf
    s = s & "Alpes-Maritimes|tjqxthqhstptt8petkpfsyojtfnttoo8uionv8ofveoruxphuvpwu2qbu1qotoqotjqx"
    s = s & vbLf
    s = s & "Ardèche|ockhojlro9m9obmmnzo2nknvnfo2nanvmzo2mhnxm1men4lmnhkpntkpnukfo4kaockh"
    s = s & vbLf
    s = s & "Ardennes|pr58pi5hp25dp35wor6knx6kmg5vmh56mx4tmv40ni43nz3wo13joc3aoh3doa3yog45og4mor4kpr58"
    s = s & vbLf
    s = s & "Ariège|gqrogrrzhdschft2h5tbhctkhntihvtthetvh9u5gwu5gctug3u1futnfetof8tfeotaemsyeyspf5s4fds2fksbfqs6fks1fyrsftrig4rvgarkgjrqgqro"
    s = s & vbLf
    s = s & "Aube|o092nx9aof9voeaho3ako0awn3b7mwb1m6b6lqaelbaalea1kv9gkw93l88rlg90lz93me8lmu8fn58gn58rnn92o092"
    s = s & vbLf
    s = s & "Aude|iur4iyrjj4rgjbrpjmr9jprhkiruk2slk1t7jlsxj7t7iat6ibtkhxtuh5tbhft2hdscgrrzgqrlh3r4hyr9i2r1iur4"
    s = s & vbLf
    s = s & "Aveyron|jumsk9njk8o5kioektoeklosl0p1kepqk2pqk0q6j3pyidoqhsoehiojh9oeheo3h5o2h8nsh2ndhmn0hwn0i1mrilmqj9lrjqmcjums"
    s = s & vbLf
    s = s & "Bas-Rhin|va79vz79wn7jwd83vp8rvj9qv1ahuua6ty9qu295tx92uc8xuh88u77wty85tx7vtn7ntw75uj7lv27mva79"
    s = s & vbLf
    s = s & "Bouches-du-Rhône|qnq1qsq6qhqjqpr5qhr7qhrhqornqbs1q4rvpnrupjrdowrfovr6pcqxowqnoxr3ohr4ogreo7r4o2qkodrdnqrbnmr0mwr0nhqinjq5nuq5nxpjo9pbp9pzq3q9qnq1"
    s = s & vbLf
    s = s & "Calvados|dl7lct7kc880bi7uav7yaj89a0869r81a17r9z7kag7aac6na36p9r6c9u649y5zba65c06eda5udl6wdh75dl7l"
    s = s & vbLf
    s = s & "Cantal|k6kak7kjkgkkktlpkbm0k6lxjumsjqmcj9lrilmqhwmuhmlmhsllhxkribkcibk3ink5isjuj7k6jik4jwkik6ka"
    s = s & vbLf
    s = s & "Charente|ejhjeui4ekiaegirebipdujadmjtd8k3d6kickkvcakocbkibvkfbyjrbjjcbiisc2iscaijc7i9cshndnhtdqhje1hqejhj"
    s = s & vbLf
    s = s & "Charente-Maritime|9fi09oic9lio97i395ht9fi0,8yh49hhf8vh98rh38yh4,aqgxb0hgbxhrcdi6c7i9caijc2isbwipbgixbkixbjjcbyjrbvkfckkrcfl5bnkzbjkmb4kbaukfaijq9ij19pipa5j09qig9yic9vhya0hw9lhf9ugva7gqa7gvaqgx"
    s = s & vbLf
    s = s & "Cher|jlcmjqcujldajudik3eak0f7j8ffivfoizg2htgihxfrhnfghseshme5gxe0hbdghtdghrd1i3cwhschhvccikcbj4crjlcm"
    s = s & vbLf
    s = s & "Corrèze|ioixiok4ibk3ibkchxkrhsllgwlrgilfg5lhfzl2fpl0fmkfftk6fnjxg4jggejkhjiui6j5ioix"
    s = s & vbLf
    s = s & "Corse-du-Sud|xjusyav1ypvfyzw1z5w1z5wozkwnzkx7zaxjzgxnz8xtz4yeyuy9ysxzyfxzy3xpy4xfyex8xrx1y3wry4whxnwixlw9xyvxxjvmxhvcxtv6xnuwxiuyxjus"
    s = s & vbLf
    s = s & "Côte-d'Or|pqcbpzccptcvq2dgpre6peejo1esnoeen0e2mvdnmodlmjcyn7bqmzbhn6b4nob2ntavoaaxosblombporc1p2c6p9c3phcepqcb"
    s = s & vbLf
    s = s & "Côtes-d'Armor|7s917w977q9x79a06uai6fac64as61ag5sal55a74iaf3ua93y9x3q9j3v9c3o8h3u8h3y7y48834p7u4o844y7t4w88578054855e8760946h8m6w8h6v8p728m758v7k8m7s91"
    s = s & vbLf
    s = s & "Creuse|htgii3gii9guilh0ixhwitibigimioixi8j5hniuh7j3h6isgwiigiijgjicgai9gfi1g8hjfyh9g0grgagjglgngwgfhtgi"
    s = s & vbLf
    s = s & "Deux-Sèvres|cbe7cmezcjgjcqgxd0gtcthcd2hgd2hocnhqcdi3bxhrb0hgaqh4aqgxb7gob0gib2g1auf5a9egb0ehb8e7bne5cbe7"
    s = s & vbLf
    s = s & "Dordogne|fnjyftk8flksfsl2fzl2g4lufrmif7n2eymtenmyekmne1mldkmsd8madbm0d5lyd0m5cjm1cqlbchl3cjkxd6kid8k3dmjte4j1eej4eijff1jdffjofcjtfnjy"
    s = s & vbLf
    s = s & "Doubs|tkcyted7tpd5tsdbsweesceosafcrlg1rgfyrgfkrsfarbezr5eiqneeqsdxqidirhd6s3cosmcqszchtgcitkcy"
    s = s & vbLf
    s = s & "Drôme|qsmkqqmrqfmtqbn2qfnbpzncq1nkpunkq0nuqdnxqfokq9ofpyonppocp8o9p8o0oco8o7nxnznxobmmo9m9ojlrockhotkcp8kpp8l9polepzl9pxm9qsmk"
    s = s & vbLf
    s = s & "Essonne|i88aiv8hio94ir9gif9thy9qhf9yh99ghc8yhj8vhi8mhs89i88a"
    s = s & vbLf
    s = s & "Eure|gr5xgy6igq6ggj74g478g57tfn8afa86ek8ke17tdj7rdl6wda5udt5ne65yej5wet64ep6af26hf56bfo65fy5sgr5x"
    s = s & vbLf
    s = s & "Eure-et-Loir|h99dhg9shea9h4amglaogaatgab0ftb4fjb2f2agemaletafeja9eg9sey9dek8kfa86fn8ag87lgi89gf8hgz9ah99d"
    s = s & vbLf
    s = s & "Finistère|3o8h3v9c3q9j3y9x3wa83fak3nay49b448be3qbq35bn2ybc2tb92qbg2gb72ibe2bbd2abm1vbm1pb00zas23ai1ua41la31fab1ga1199w1g9p1i9v2b9u209s249n1o9r229f0x9q0y8z1d8x1e8p1x8i218o2b8m2u8c2w8l318i358p388c3o8h"
    s = s & vbLf
    s = s & "Gard|nzo2o4oqofp2nxpjnuq5njq5nhqimwr0moqwmlqjmsqdmpq0mbpsm7pilvpglup7lop6lapkkrpel0p2kloskrojleoolmofm1omm9o7m3npmdngmhnxmzo2nanvnfo2nknvnzo2"
    s = s & vbLf
    s = s & "Gers|edouenoyefpaeppderptfhqhf5qrf0rceir5e2rid2rbckqgbyqic5pccip6cqpecrp7d4p0dbp3dqovedou"
    s = s & vbLf
    s = s & "Gironde|aukfb4kbbjkmblkxbzl4cnl3cmm3dcm1d7m5damectmkd0mtcjnbclnrcdnucho3c8oac0o5bzoebnocbmo2aznha5nka4na9xn79ine9nmqa0mq9omc9hmu9rjs9zjia0jqankab7lwb3lgbdljayl6aukf"
    s = s & vbLf
    s = s & "Haute-Rhin|v4ahv8b1uybyv5ceuvcjuucsupcqupcxuad0trccttbxtebku89uv4ah"
    s = s & vbLf
    s = s & "Haute-Corse|zkwnz5woz5w1yzw1ypvfyav1xjusxrunxvu3y2u6ywtkzbtrzhskzqsnzptwzwu5zzv3zzvnzkwczkwn"
    s = s & vbLf
    s = s & "Haute-Garonne|hjr4h3r4glrqg8rlg6rvftrifyrsflrzfqs6fmsbf6s3eyspemsyeotae6t6e7tpdqtpdrt2e5sre2sidvsmdysddns5eir5f0rcf6qqfgqnewptffpqfmpvfwpqfrpmfxphgdpdgfpqgsq8gpqehcqxhkquhjr4"
    s = s & vbLf
    s = s & "Haute-Loire|m2kan5k5n8kknjkrnfl4n9l2n9lemrlzmgm0m3meljm4lhlzl3m6kmlekpl5kgkkk7kjk6kakpk2l5k3lfkbm2ka"
    s = s & vbLf
    s = s & "Haute-Marne|os8hoz8tpx9gpv9rpz9oqf9zqka6qfalr0b5qiboqjc0puc3ppcdphcep9c3p2c6orc1oqbho2auo3akoeahof9vnx99og8so98nob8ios8h"
    s = s & vbLf
    s = s & "Haute-Saône|tabjt3bwt5cjsmcqs3corwcyqldjq1dfptcvq0clpzccpqcbptc4qhc2qibor5b0r7b4rhawrtb5s6b4shbassb4tabj"
    s = s & vbLf
    s = s & "Haute-Savoie|t6itsyizsiicryj4rliur9ivqyilqthorihirwh8rsgws0gmslget4ght9h2t4hgtdhktbhttihttri9tliit7imt6it"
    s = s & vbLf
    s = s & "Haute-Vienne|g0grfyh9gfi1gai9gjicgiijgwiih5irh8j4gyj4gejkg4jgfnjyfcjtffjof1jdeijfeej4e4j1ebipegirekiaeui4ekhtejh6ffgnfuglg0gr"
    s = s & vbLf
    s = s & "Hautes-Alpes|ssl3t2lvtom2tumot6mystnhsengs5n6runqrfnfr5nor2o4quo1r0oeqhoeqdnxpxnrpyndqfnbqbn5qfmtqqmrqumgrbm4s5m1s2ljrtlirxl3sdldssl3"
    s = s & vbLf
    s = s & "Hautes-Pyrénées|e2ridns5dysddvsme2sie5srdrt2dqtpdftmd8tscztlcdtpc6tcbtt7busoc3shcmrfccqickqgd2rbe2ri"
    s = s & vbLf
    s = s & "Hauts-de-Seine|i47ri07wi981i78chu7yhy7oi87ji47r"
    s = s & vbLf
    s = s & "Hérault|mmqomcqol6rmkirujprhjmr9jbrpitrbj2qzj1qdjdqfjqq5k0q6k2pqkepqkrpelapklop6mpq0msqdmmqo"
    s = s & vbLf
    s = s & "Ille-et-Vilaine|8o8n919a9g919x95a1ax9ob39ibp8zbj8gbx7lc37hc87cbx7kbi7ebg7db270aw78ao6zag79a07q9x7u9o7w957m8p7p8h818f858r8o8n"
    s = s & vbLf
    s = s & "Indre|h2dpgxe0hme5hseshnfghxfrhxgchqgjgygfglgngagjg0grfuglfggnfeg7evfweqfceyfcf6effleffve4ftdsghdggsdgh2dp"
    s = s & vbLf
    s = s & "Indre-et-Loire|ftdsfve4fleff6efevfdemf9e0egdyenddepdbebd1e9cqdxd6ccdicfdjc8e4bzenc3eoccf3ccfcd1f8dbftds"
    s = s & vbLf
    s = s & "Isère|qaj8qnjzr1k5r2jur8jtrkk0rqkarkkjrmkzrwl1rtlis1lis5lss4m2rbm4qsmkpxm9pzl9prlep8l9p4kjotkcockho7k4ohjlobjfoujep6j2oziup2impdirprifqaj8"
    s = s & vbLf
    s = s & "Jura|qidiqsdxqneer5eirbezrsfargfkrefvrlg2r5gvqlh2qegsq1h3pkgipugappg4pufopof3pxezpeejpre6q2dgqidi"
    s = s & vbLf
    s = s & "Landes|c8oac9ojcwoocpp0cqpechp6c0pfbzqjbiqobgqib7qpaoql9qqv9mqm9cqt8uqq9ine9xn7a4naa5nkaznhbmo2bnocbzoec0o5c8oa"
    s = s & vbLf
    s = s & "Loir-et-Cher|gaazgeb0gdbrgqbvgvc5h1c6h4bzi0c4hschi3cwhrd1hqdihbdgh5dqgsdgghdgftdsf8dbfcd1f3cceoccenc3e2c1enb3emalf2agfjb2gaaz"
    s = s & vbLf
    s = s & "Loire|nbh7nfhgmyhtnbikn9j3nkjgo0jknzjuo8jzo8k9nukfntkpn8kkn5k5m3kbm9jrlmirlpidlki6lxhzlsh6m2h1m3h9mchen5henbh7"
    s = s & vbLf
    s = s & "Loire-Atlantique|9ibp9pc7a3ce9pcg9qcna7cqabd39bdb9ndn9ke39ueb9ge793ep8yed8see8uex8eew7me473dy79dv7cdg7wdg8cdq7zdg7add6ydl6cdf6lde6bd46qd06kct6ucu6yco77cs7lc38gbx8zbj9ibp"
    s = s & vbLf
    s = s & "Loiret|if9tiqa7ikagjxafk7aujvbajvbojibsjtcgjhcpj4criwcgi1c9hwc3h4bzgyc7gqbvgdbrgaath4amhf9yhy9qif9t"
    s = s & vbLf
    s = s & "Lot|hmlmhymyh2ndh8nuglo4gfo1geo9g6o2fwobfcnyf0n6frmig3lzg3ljgclegwlrhmlm"
    s = s & vbLf
    s = s & "Lot-et-Garonne|f7n2f0n6f6nqesnreqnzewo3erokejoke8oxdzotcrp7cwooc9ojc8oacho3cdnuclnrcjnbd0mtctmmcwmgd2mkdamedkmse1mlekmnenmyeymtf7n2"
    s = s & vbLf
    s = s & "Lozère|m1memdngm3npm9o7m1omlkofleool6ook8o5k9njjumsk6lxkbm0kvlpl3m6lhlzm1me"
    s = s & vbLf
    s = s & "Maine-et-Loire|bjbsc2bwc8c8ccc4d6cccqdxckdwcae9c5e4b8e7b7eeavei9qed9te89ke39ndn9bdbabd3a7cq9ocja3ce9pc79iblb1bvbjbs"
    s = s & vbLf
    s = s & "Manche|9u659r6ca36pac6nag7a9z7ka17r9r81ai89ar8haq8tag959g91919a8o8n998n8v8h8n7y8v7a8n798m6m8r6l8l6m8f65835z7y5j82577t4u8m53944v9h4x9k569d5f9n649u65"
    s = s & vbLf
    s = s & "Marne|or6kow7eok84os8hob8io98nog8so88uoa91nn92n58rn58gmk8hlz93lg90l18nkx82lk7dlc79lf6wlq6tlh6bm261mg64mi5ynx6kor6k"
    s = s & vbLf
    s = s & "Mayenne|cg9lc89nc0aobqasbub4bmb6bnbebhbhblbrb1bv9ibl9ob3a1ax9x95ag95ar9dbd94bq96bz8ycf9dcg9l"
    s = s & vbLf
    s = s & "Meurhe-et-Moselle|r35prb6ir577rl7ms17orz7ws685tj8qtx93t89isr99s89jry9er79oqx9gr198qo96ql89qv76qn6zqk61qe5uq15ypx5rqm5gr35p"
    s = s & vbLf
    s = s & "Meuse|pz5nq15yqe5uqk61qn6zqv76ql89qo96pz9gov8qok84ow7eop6rp35wp25dpi5hpr58pz5n"
    s = s & vbLf
    s = s & "Morbihan|4xda4zdf4odd4ld44xda,6zag78ao70aw7db27ebg7kbi7cbx7hcc77cs6yco6jcv6gcq6sco65cn69ci5ncp5gch5uci60c95qc65fcd5bc45ecg4xcc50cs4wcs4qc54xbv4rbt4pc44dc04jc14dby4jbo44bz3vbl48be49b43nay3fak3ua94iaf4vad4za65sal61ag64as6fac6zag"
    s = s & vbLf
    s = s & "Moselle|va79v27muj7ltw75tn7qtx7vty85u77wuh88uc8xtx93tj8qs685rz7ws17orl7mr577rb6ir35prg5trt5msg5ut16utj6ott70tw6vud71up6tva79"
    s = s & vbLf
    s = s & "Nièvre|mmd9modlmwdrmvdxmie2mjecmdegmlevmhf8lwfilqfcldfel4fpkxfhkdfkk1fdk3eajudijldajqcujkcjk6cfk9cmkrcsl4cql4chlod0lwd4m0cxm2d5m8d3mdddmmd9"
    s = s & vbLf
    s = s & "Nord|mo3ymc3vmb3pko3tk53okb30jz2wk22pjw2ik22ajv23je1xjl1mjh1ij91nio1mid1hid13i010hm09iq00iy0giw0vjc19jm1eju16k814kh1ekl21le26lm2tlr2mmf2nmo2ymt2wmo3emv3nmo3y"
    s = s & vbLf
    s = s & "Oise|k74wkb5vjt69jz6fju6qk86tk272ja75i86rhm6nh66tgp6kgq6ggy6igr61gw5lgr5mgo55gv4oh34wi74yj15djm4vk74w"
    s = s & vbLf
    s = s & "Orne|dl7ldm7te17ted85ec8gew94ew9jeg9seka9dk9sdh9cdb99cg9lcf9dbz8ybq96bd94ar9dag95ar8hai89av7ybk7ubp80c880ct7kdl7l"
    s = s & vbLf
    s = s & "Paris|im7vil81i07wi47rim7v"
    s = s & vbLf
    s = s & "Pas-de-Calais|k53oju3ljk3tji3ljb3qj73ej53kiv3eig3iid3cil34i830hp35hc2pgk2ngd2fgi1wgf0shm09i010id13id1hj91njh1ijl1mje1xjv23k22ajw2ik22pjz2wkb30k53o"
    s = s & vbLf
    s = s & "Puy-de-Dôme|lli5lmirm9jrm2kalfkbl5k3kpk2jwkijik4j7k6iojsirj3igimixi3iuhij4hij9h7jfhbjnh3jxhnkphukzhrl1i0lli5"
    s = s & vbLf
    s = s & "Pyrénées-Atlantiques|bzqjcgqqcmrfc3shbusobtt7bjtdb5teapss9qsl9ese9ds797si8zsg95rq8srm8lrq85re8uqq9cqt9mqm9qqvaoqlb7qpbgqibiqobzqj"
    s = s & vbLf
    s = s & "Pyrénées-Orientales|k1t7k1u6k9ubkcunjquhirv0i2unhguxh9ulgqudgxu4hbu4hetvhxtuiatmiat6j7t7jlsxk1t7"
    s = s & vbLf
    s = s & "Rhône|obheo6i4okifoliop2imoziup6j2oujeobjfohjlo8jznzjunxjhnkjgnbj8nciwn7iunbikmyhtnfhgnegyo0gzo4hcobhe"
    s = s & vbLf
    s = s & "Saône-et-Loire|peejpxezpof3pufoppfzpsgcoog7obheo4hcnxgynth3negyn5hem3h9m2h1mdgumbgclqg2lffelqfclwfimhf8mlevmdegmjecmie2mwdxnoeeo1espeej"
    s = s & vbLf
    s = s & "Sarthe|eja9etagejapenb3edbqe2bwe1c4djc8dicfccc4c8c8c2bwbjbsbnbnbhbhbnbebmb6bub4bqasc0aoc99mcp9ldb99dh9cdk9seja9"
    s = s & vbLf
    s = s & "Savoie|t6itt8j3tmjatojru3k3tykmtel2t2kzshl6seldrmkzrkkjrqkarkk0r8jtr2jur1k5qnjzqaj8qoj0qui8r9ivrliurwj4siicsyizt6it"
    s = s & vbLf
    s = s & "Seien-et-Marne|l37xkw8al88rkw93ks9lk19njqaeikagiqa7if9sir9giw73k972kb7dl37x"
    s = s & vbLf
    s = s & "Seine-Maritime|gv4ogo4vgu4ygo53gq5jgw5lgr5xfy5sfo65f56bf26hep6aet64ej5wea5zdt5nde5scq5jd54te74afg3zfx3mgo48gv4o"
    s = s & vbLf
    s = s & "Seine-Saint-Denis|iw83if7ri47ri87jiu7diw83"
    s = s & vbLf
    s = s & "Somme|gh2jhc2php35i830il34id3cig3iiv3ej53kj73ejb3qji3ljk3tju3lk53okd3wk24kk74wjm4vj15di74yh34wgo48fx3mga33gn36gc2vgh2j"
    s = s & vbLf
    s = s & "Tarn|jqq5jdqfj1qdiyr3i2r1hzr9hnr8hkquhcqxgpqegsq8gfpqgdp8gpozgmoogxoqhsoeinoyj3pyjoq0jqq5"
    s = s & vbLf
    s = s & "Tarn-et-Garonne|h6nvh5o2heo3h8ocheohgxoqgmoogpozgapffxphfrpmfwpqfmpvffpqerpteppdefpaenoyefozedorerokewo3eqnzetnqfbnpfcnyfwobg6o2geo9gfo1glo4h6nv"
    s = s & vbLf
    s = s & "Territoire de Belfort|tebkttbxtrccu2clu1crtpcptlcytickt6cdt3bwtebk"
    s = s & vbLf
    s = s & "Val-d'Oise|iw73im7iia7hhu7thv7fhi7lh375gj74gp6kh66thm6ni86riw73"
    s = s & vbLf
    s = s & "Val-de-Marne|iw83iv8hi88ai981il81im7viw83"
    s = s & vbLf
    s = s & "Var|stptthqhtjqxtdr5t2r4sqrmsyrnsxrws6s4s6sbrps8roshrhsirksdr4s5qys6r5scqtsfqpscqts9qgrzqornqhrhqhr7qpr5qhqgqsq6qppxr4pzrcq8rvpss4q0scpsstpt"
    s = s & vbLf
    s = s & "Vaucluse|q1onq1p8q9pdq4pqqfpqqmq2q3q9p9pzo9pbofp0o4oqnznxo7nxoco8p8o0p8o9ppocq1on,ojnzornkoxnrojnz"
    s = s & vbLf
    s = s & "Vendée|9qedaceiauf5b2g1b0gib7gob0gua7gva7gq9ogu9lh198gr91gs8vgi8lgh86g485g97wfk7cf27pec8eew8rey8wev8see8yed93ep9ge79qed"
    s = s & vbLf
    s = s & "Vienne|cqdxd1e9dbebddepdyendyege6ekesffetftfeg7fggnejh6elhjeahie1hqdqhjdnhtd8hrcthcd0gtcqgxcjgjcmezcbe7ckdwcqdx"
    s = s & vbLf
    s = s & "Vosges|u89utjbhtbbkssb4shbas6b4rtb5rhawr7b4r6b0r1b5qrb3qfalqka6q19ppw9spu9kqt95r198qx9gr79ory9es89jsr99t89itx93u295ty9qu89u"
    s = s & vbLf
    s = s & "Yonne|n3b7mzbhn7bqmjcymmd9mfddm8d3m1d4m0cxlvd4lcctl4chl4cqkpcsk9cmk6cfjtcgjibxjvbojvbak7azjxafjqaek09zjz9pkr9mkw9glea1lbaalqaem6b6mwb1n3b7"
    s = s & vbLf
    s = s & "Yvelines|hu7ti086hk8hhj8vh59dgf8hgi89g478h175hi7lhv7fhu7t"
    s = s & vbLf
    MapData_fr = Left$(s, Len(s) - 1)
End Function

Private Function MapData_gb() As String
    Dim s As String
    s = s & "1038|1295"
    s = s & vbLf
    s = s & "East Ayrshire|hmgyhohdi3hbi5hjhvi7hji6haiqh8i8h0hxh7hxhahih0h9h5h2gwh0h4gphmgy"
    s = s & vbLf
    s = s & "East Dunbartonshire|hufwhzg7hfg8hkfuhufw"
    s = s & vbLf
    s = s & "East Renfrewshire|hmglhmgyh4gphfgihmgl"
    s = s & vbLf
    s = s & "Glasgow|hsg9hxghhfglhfg8hsg9"
    s = s & vbLf
    s = s & "Inverclyde|gwg5gygfgfgdgkg2gwg5"
    s = s & vbLf
    s = s & "North Ayshire|gogdgwgoh4gpgwh0h4h5gvhcgdgvgfgdgogd"
    s = s & vbLf
    s = s & "North Lanarkshire|i2fviggcimgbikgmiagshrg8i0g6hufwi2fv"
    s = s & vbLf
    s = s & "Renfrewshire|h6g5hfgigwgogogdgygfgwg5h6g5"
    s = s & vbLf
    s = s & "South Ayrshire|h7iogvitgwj0gcj7g4j4gji4gwhngsheh0h9hahih7hxh0hxh9i9h7io"
    s = s & vbLf
    s = s & "South Lanarkshire|hxghiagsiugkj7gviyh8j0huisi8iehqi4hoi3hbhohdhlgphqghhxgh"
    s = s & vbLf
    s = s & "West Dunbartonshire|hefzhfgdgzg3gyfnhefz"
    s = s & vbLf
    s = s & "Aberdeen|lqbvlocbl5cclabvlqbv"
    s = s & vbLf
    s = s & "Aberdeenshire|lqbvl9bxl5cclocbled1kzdhkndckjcwk6cojucrjpczjfcvj3d1igcvikcdjaccjlbsjxbqjyb2khaykaablxaem9b3lqbv"
    s = s & vbLf
    s = s & "Moray|kaabkhayjyb2jxbqjlbsjacciqccj4c0j1bmj8bdj0b4ilbbijalj6a9jsafkaab"
    s = s & vbLf
    s = s & "Falkirk|ikfrj0fwifg9i2fvikfr"
    s = s & vbLf
    s = s & "Stirling|iefaicfjikfrhkfuhkg1hcg0hafrgyfmgvevgieph4e7hte8hwedhqefhoeuiefa"
    s = s & vbLf
    s = s & "Clackmannanshire|irfhikfoicfhijf7iwfbirfh"
    s = s & vbLf
    s = s & "Perthshire and Kinross|igcvj7d0jbdjjsdxjme8juefjcepjhewj9f2jgf9j8fgirfhiwfbiefahrexhnephwedhte8hjechfe5gtebgse4h1e1grdqgzdnh4dah9ddhrcxigcv"
    s = s & vbLf
    s = s & "Angus|kzdhkudzkgedk5e7jqecjme6jsdxjbdjj7d0jfcvjpczjucrk6cokjcwkndckzdh"
    s = s & vbLf
    s = s & "Dundee|kaedjseck5e7kaed"
    s = s & vbLf
    s = s & "Fife|ikfoivffjffdj9f1jhewjgerk4efkaehkbeskqezkcfak0f8jnfpjbftikfo"
    s = s & vbLf
    s = s & "East Lothian|l5g2l2gckagijug3kbfpl5g2"
    s = s & vbLf
    s = s & "Edinburgh|jsg3jsgaj7gij3fxjsg3"
    s = s & vbLf
    s = s & "Midlothian|kagijpgvjlgkjagjjsgajsg3kagi"
    s = s & vbLf
    s = s & "West Lothian|j3fxj4gnilgnimgbifgaj3fx"
    s = s & vbLf
    s = s & "Scottish Borders|lrgkl7h3lfhrkyi0k8itk5iajviajkhzjdi2jhhsiyhrj8gijggnjlgkjpgvk2gik4gml2gcl5g2lkg7lrgk"
    s = s & vbLf
    s = s & "Darlington|mvkwmtl1mekqmfkjmwkimvkw"
    s = s & vbLf
    s = s & "Durham|mljkmsjvn1jmn7k3n1kcmsklmfkjm7kwlikzl5k7l8jwltjnlzjqm5jimljk"
    s = s & vbLf
    s = s & "Hartlepool|nbkgmykfn7k3nck6nbkg"
    s = s & vbLf
    s = s & "Middlesbrough|n9klncktn7kvn4kon9kl"
    s = s & vbLf
    s = s & "Redcar and Cleveland|o3knnzkvngkun9kinfkco3kn"
    s = s & vbLf
    s = s & "Stockton-on-Tees|nakhn4kqn7kvmvkwmykfnakh"
    s = s & vbLf
    s = s & "Northumberland|mtiymeiylzjqltjnlfjxl2jpkrjskpjbkwixkjikksi6lghpl7h3loglmihamtiy"
    s = s & vbLf
    s = s & "Hampshire|nmv5o0v6o6vfnzvno5vznvwantwundwunex1mxwimtwmn3wzmmx8m7x2m6wjlwwcmjwgmdvjmovimpv8mxv3nmv5"
    s = s & vbLf
    s = s & "Southampton|n3wsmuwjn3wkn3ws"
    s = s & vbLf
    s = s & "Milton Keynes|ohsqobt7nxsxnwsnobseohsq"
    s = s & vbLf
    s = s & "Gloucestershire|mgt3mgu4lpu5lbufktu4l2trkkuakjtqkmtil0tdkyszlct5liswlkt2m4t0m2sum9somjsymgt3"
    s = s & vbLf
    s = s & "Buckinghamshire|nxsxojtmo6tloktwomurohuloaupo7uhnvuinwtynhtrnkt2nesznrssnxsx"
    s = s & vbLf
    s = s & "Hertfordshire|pot1pwtgputqpltspiu3p9u2omudoktwobtuo7tjogtoovtmott4p2t4p9stpcszpisvpot1"
    s = s & vbLf
    s = s & "Bath and North East Somerset|l9v9kyvfkhv7kuuylauxl9v9"
    s = s & vbLf
    s = s & "Bristol|kuuykmv2kjukkuurkuuy"
    s = s & vbLf
    s = s & "North Somerset|kmv2kcvcjzvcjzv2kcupkmutkmv2"
    s = s & vbLf
    s = s & "South Gloucestershire|lbuflauxl2uzkvuzkuurkjukktu4lbuf"
    s = s & vbLf
    s = s & "Somerset|khv9kyvflbval6wdkywhkswbkowpk1wwjnwhj5w8itwaiuw4ievuimvjjwvojwv9k5vdkhv9"
    s = s & vbLf
    s = s & "Devon|k1wwk6wzjyxaj9xkj2xdj0xxiqy6iyygirykiqyvihywi6ykhzymhvygi0yahny3hqxxhdx3h6x0hbwsh2wkh3wahiwahpw2hnvoiiviilvqievuiuw4itwaj8w9k1ww"
    s = s & vbLf
    s = s & "Bournemouth|m6x8lyx6m6x8"
    s = s & vbLf
    s = s & "Dorset|lwwcm6wjm7x2mfx6ltx2lnxblwxdluxnl2xhkyxvkixbk1x8k3wukowpkswbkywhl6wdl7w1lmwglwwc"
    s = s & vbLf
    s = s & "Poole|lyx5lxxclrx8ltx2lyx5"
    s = s & vbLf
    s = s & "Cambridgeshire|pvqnpzrdqdrmq9rrqhs4q7s7qiscq9sxpxsrpot1pisvpbsypaslp5slomruoxrjorr7p0rdpvqn"
    s = s & vbLf
    s = s & "Leicestershire|obqlo1qpo6rdnxrdnwrkndrsmnr4moqln4q7nbqinpqeo4pvobql"
    s = s & vbLf
    s = s & "Kingston upon Hull|ozncopneotn6oznc"
    s = s & vbLf
    s = s & "North East Lincolnshire|plo1pbodp1nqplo1"
    s = s & vbLf
    s = s & "North Lincolnshire|p6nponnzoto2olo8o5o2o2o9nuo9nunvobnfojnjoynep6np"
    s = s & vbLf
    s = s & "Derby|mvqamnq6mrpymxq2mvqa"
    s = s & vbLf
    s = s & "Derbyshire|m5o2mjorndotn2pln8q5mlqsmdqnmjqbm3q2maprm6p9ltoylsocm0o0m5o2"
    s = s & vbLf
    s = s & "Barking and Dagenham|puuopoukptucpuuo"
    s = s & vbLf
    s = s & "Bexley|puuopuv0pouwpuuo"
    s = s & vbLf
    s = s & "Brent|p5uioxuip1ucp5ui"
    s = s & vbLf
    s = s & "Bromley|pouwpuv1povepeuypouw"
    s = s & vbLf
    s = s & "Camden|paugpbuop5uipaug"
    s = s & vbLf
    s = s & "Croydon|peuypkv9pavdpeuy"
    s = s & vbLf
    s = s & "Ealing|p3ulouuposukp3ul"
    s = s & vbLf
    s = s & "Enfield|piu3phucpaubp9u2piu3"
    s = s & vbLf
    s = s & "Greenwich|pouwpiuppruopouw"
    s = s & vbLf
    s = s & "Hammersmith and Fulham|p5ump6usp5um"
    s = s & vbLf
    s = s & "Hounslow|p3upotuyopuvotupp3up"
    s = s & vbLf
    s = s & "Islington|pduhpculpduh"
    s = s & vbLf
    s = s & "Kensington and Chelsea|p9uqp5ump9uq"
    s = s & vbLf
    s = s & "Merton|pauyp5v2p3uwpauy"
    s = s & vbLf
    s = s & "Redbridge|ptuapruipluipkuaptua"
    s = s & vbLf
    s = s & "Richmond upon Thames|p5uroyv2otuyp5ur"
    s = s & vbLf
    s = s & "Sutton|pav1pav9p4v8p3v2pav1"
    s = s & vbLf
    s = s & "Tower Hamlets|pkuopfulpkuo"
    s = s & vbLf
    s = s & "Waltham Forest|plu9piuiplu9"
    s = s & vbLf
    s = s & "Wandsworth|pauyp3utpauppauy"
    s = s & vbLf
    s = s & "Westminster|pbuop5umpbuo"
    s = s & vbLf
    s = s & "Lincolnshire|p0nrp8nwpbodplo1pzohq6pgpkq3q2qjpnqqplqwomqyorqsobqlo4q6o5p7ocozo3ozo1obo5o2oeo3oeo9ooo7oto1onnzp0nr"
    s = s & vbLf
    s = s & "Belfast|eikcepkjeekpe8kceikc"
    s = s & vbLf
    s = s & "Derry|c7j1cgjsccjubpjdbtj2c7j1"
    s = s & vbLf
    s = s & "Omagh|cmjycjkpbhl4bhkob8kkb9kfbnkdc3k0cmjy"
    s = s & vbLf
    s = s & "Armagh|dbkydll6dolkcylvcqlecvl4dbky"
    s = s & vbLf
    s = s & "Newry and Mourne|e9loealxellveamddom4dkmad3m9d5ltdille9lo"
    s = s & vbLf
    s = s & "Banbridge|egl8eelne5lodplldll6e1l0egl8"
    s = s & vbLf
    s = s & "Craigavon|dvkjdyl4dhl8d9ktdvkj"
    s = s & vbLf
    s = s & "Dungannon|ddkpdbkycvl4cqlecgl4c2lfbtl2cakxckklddkp"
    s = s & vbLf
    s = s & "Lisburn|efknelkwecl8dyl2dskme8kfefkn"
    s = s & vbLf
    s = s & "Cookstown|dfk5dkkdddkpckklcjk1dfk5"
    s = s & vbLf
    s = s & "Antrim|e7jve9kedjkmdgjwe7jv"
    s = s & vbLf
    s = s & "Magherafelt|dejhdfk5cjk1czjfdejh"
    s = s & vbLf
    s = s & "Ballymena|e5j8egjrdgjwdijbdzj3e5j8"
    s = s & vbLf
    s = s & "Larne|exjyecjwegjqe5j8eej0edj9exjy"
    s = s & vbLf
    s = s & "Carrickfergus|exjyelk8ekjyexjy"
    s = s & vbLf
    s = s & "Newtownabbey|ekjyeikce9kae7jvekjy"
    s = s & vbLf
    s = s & "North Down|f5k9f0kgelkfetk8f5k9"
    s = s & vbLf
    s = s & "Down|f1kyewlbf4l7f5lkealxe7lpeelneil0enkvf1ky"
    s = s & vbLf
    s = s & "Coleraine|deipd7iyddjdcwjhcsimdcigdeip"
    s = s & vbLf
    s = s & "Ballymoney|dzj3dejhd7iydciqdniqdxisdzj3"
    s = s & vbLf
    s = s & "Limavady|csimcwjncgjsc5j3cgiyckikcsim"
    s = s & vbLf
    s = s & "Castlereagh|etkgelkwefknetkg"
    s = s & vbLf
    s = s & "Carmarthenshire|iksnirswilthhwu5hhu3hetqgwtxgvtngntmgstch5t6h1swhnsxhyspiksn"
    s = s & vbLf
    s = s & "Ceredigion|iksnhysphnsxgsstgtsmh5slhps4hzrai7r8ifrgilreijrliqrwilrziksn"
    s = s & vbLf
    s = s & "Pembrokeshire|h1sxh5t6gntlgwtogru6g6uag0u2gitzgjtpgctsgdtyfvu2frtxg0trfztjfnthfntcg3sygiszgqsoh1sx"
    s = s & vbLf
    s = s & "Halton|k3orjrotjmofjvock3or"
    s = s & vbLf
    s = s & "Cornwall|hpy4hjyahqyjhgydgsyhg7z4g4yyfzzag4zefvzqfnzcfcz6f5zfewzfexz2fmyrg4y7g6xugixxgdxoglxnh0x2h2wkh8wkh6x0hdx3hpy4"
    s = s & vbLf
    s = s & "Powys|joqfk0qnjpr5jqrbjzr9jjrkk1rxjpsmjvtfjptnjatqj6tliutuiituirswijsmilrziqrwijrlilreifrgi7r8igqtitqriuqdj2q7j8q6jgqhjoqf"
    s = s & vbLf
    s = s & "Bridgend|j2univuxikupijukirujiqu8j1uaj2un"
    s = s & vbLf
    s = s & "Caerphilly|jqu0jwucjrujjiujjbtqjqu0"
    s = s & vbLf
    s = s & "Merthyr Tydfil|jbtqjdu6j4tuj6tmjbtq"
    s = s & vbLf
    s = s & "Rhondda, Cynon, Taff|j4tnjiujjeuoj2univu4iutuj4tn"
    s = s & vbLf
    s = s & "Cardiff|jrujjoutjgusjiujjruj"
    s = s & vbLf
    s = s & "Vale of Glamorgan|jeuojlv0ivuxj2unjeuo"
    s = s & vbLf
    s = s & "Neath Port Talbot|igtqivtxixu7iqu8inuliauaieu2i7ttigtq"
    s = s & vbLf
    s = s & "Swansea|i7ttieu2i4uhhjuhhjuahwu8i7tt"
    s = s & vbLf
    s = s & "York|ntmknsmwnmmynemxn8mnnimcntmk"
    s = s & vbLf
    s = s & "Telford and Wrekin|l7qll0r1kkqll2qcl7ql"
    s = s & vbLf
    s = s & "Blackburn with Darwen|l5nkkvnpkvn9l1n9l5nk"
    s = s & vbLf
    s = s & "Lancashire|kzlqksm3lgmllqn0lbnqkzn8krnskjnskbo5k0o2jwnxk4ncjwnbk1mzjwmpk7mlk9mfk3mdkbm2k9lxkklykzlq"
    s = s & vbLf
    s = s & "East Riding of Yorkshire|p6lzpem4p4mepsnvpnnnpbnoovn6opneobndnynqnjnmninfntnenvmgoamgoslxp6lz"
    s = s & vbLf
    s = s & "Denbighshire|jppjjrpvj2q7j5puiuphj2p7izoqjaoljbp1jppj"
    s = s & vbLf
    s = s & "Flintshire|jsowk4p6jppjjbp1j8oojsow"
    s = s & vbLf
    s = s & "Wrexham|kgpvkcq3jxpxjoqfjhqhj7q7jdpzjrpvjppkk0pakgpv"
    s = s & vbLf
    s = s & "Anglesey|hposhzoqhwoxhbpchdp5h5p6h0ouh0ohhhodhpos"
    s = s & vbLf
    s = s & "Conwy|izoqj2p7iuphj2pkj3puitpqihpyiapqi4pri7p3i3oyieotibonimotizoq"
    s = s & vbLf
    s = s & "Gwynedd|j3puitqrigqti7r8hzr9hur2i3qmhtqdhxq0hbq4h4qggnqghuozi3oyi7p3i4priapqihpyitpqj3pu"
    s = s & vbLf
    s = s & "Blaenau Gwent|jntnjqu0jetpjntn"
    s = s & vbLf
    s = s & "Monmouthshire|kltmkkuakbuhkbu7k0u9jutrjntnjvtfjut3kltm"
    s = s & vbLf
    s = s & "Newport|kbuhjtunjquekau6kbuh"
    s = s & vbLf
    s = s & "Torfaen|k0u9jtu9jptpk0u9"
    s = s & vbLf
    s = s & "Strabane|cgjscojxbwk2bnkdb7kiark7bhk1bpjdcgjs"
    s = s & vbLf
    s = s & "Fermanagh|b7kibhkobhl4btl2c4ldc7lqbwm3awlsauljacl1amkpb7ki"
    s = s & vbLf
    s = s & "Ards|f1kyeqkyeokretkgf5k9fekyf9ldf6ksewklf1ky"
    s = s & vbLf
    s = s & "Dumfries and Galloway|j0hujhhsjdi2jkhzjviak6ibk8itjwj1juj9ivj7ivjkifjkiejri2jyhyjrhujyhpjmhkjqhbjihdk9ghjmgajtghkegbkcfxjlfxj5g7jhg5j7gwj0gvith8imhaiqhji6hui9i4hoiehqiri9j0hu"
    s = s & vbLf
    s = s & "Cumbria|l8jwl5k7ljkxl5lbl8lokklyk9lxkblnk2lyjvlqjom9jim4jklmjdluirksj8jkjhjijfjdjwjcjsjcjwj1kjikkwixkpjbkrjsl2jpl8jw"
    s = s & vbLf
    s = s & "North Yorkshire|p6lzoslxoamgntmknmmcnemen9mrnemxnsmwntneninfnjnmn9nqn1mnmdmslxmmlrmzksm2kzlql8lnl5lblcl0lxkzmckqmtl1mtkunzkvo3knojkyp6lz"
    s = s & vbLf
    s = s & "Plymouth|hvyghsy6i0ybhvyg"
    s = s & vbLf
    s = s & "Torbay|j0xxizydiqy6j0xx"
    s = s & vbLf
    s = s & "Essex|qasuqtssr0t6rxt7rstfrythrptqrhtrrdtjr6tvqutyratxrbuar3ujqtufqlunq5uhq0u9ppucpiu6pltspwtnpqsvqasu"
    s = s & vbLf
    s = s & "Suffolk|ssrasisrs1t8rrsyrwt6r0t6qtssqasuqiscq7s7qhs5q9rrqdrmqsrkqurrrsrvs7rjsmrjsnrassra"
    s = s & vbLf
    s = s & "Norfolk|ssrasnrasmrjs7rjrsrvqyrsqsrkqdrmq0rfpvqnq2qeq9qiqipwrcpurxpzslqhssra"
    s = s & vbLf
    s = s & "Brighton and Hove|pawppkx1p5wvpawp"
    s = s & vbLf
    s = s & "Havering|q5uhpwuqptuaq0u9q5uh"
    s = s & vbLf
    s = s & "Thurrock|qkumq7uupyurq5uhqkum"
    s = s & vbLf
    s = s & "East Sussex|r5wkq8wxq1x5pkx1pawppkvvpsvuq5vxqlwbqywbr5wk"
    s = s & vbLf
    s = s & "Medway|qsv1qnvaqdv7qhuqqvusqkuyqsv1"
    s = s & vbLf
    s = s & "Southend-on-Sea|r3ujqqujqtufr3uj"
    s = s & vbLf
    s = s & "Orkney|jh6fjm6njh6rjp6pje6sj56gja6bjh6f,jn5ljy5ujp62kc63k96akg66kh6bka6gjz67jk6cji5yjc67jc5njn5l,l253ki5gko54l253,k14xjz51k958k55bjt50k14x"
    s = s & vbLf
    s = s & "Highland|duckdsctdicmdocgduck,drabe2ape2bmejbuf0brefciebcjeccbenc0edc2e9bve6c7e1bzdrc3dubzdpc0dgbmdrbmddb9d9bid3bgcwb7d0ayd8b6d5andrb4dkaidrab,ijalilbbj0b4j8bdj1bmj4c0ikcdigcvhrcxh9ddh4dagrdtgcdrg2dxfmdrg8dkfrdkfzd8eyeaete1eme4ecdtendvesdmf7dmdxdme0dfetdcemd7ezd1eiczeocnf8cnercgevc9fgcaeyc4f5brfgbvfabqfebleubnfdb9f6bgf2b9epbgenaqf0ayf9auezauepajeqaceyabepa7ep9wex9sf3a3f29lfb9tfg9nft9ufj9jg39wfd92fn94fr8vfh8igc8mfw87fy7zg682g07pg87agi7dgk7mgm7dgu7jgn7wh17gha7kh57vhf7li17ej97dj874jw79jp85i29khx9hi29shj9thc9ni09yih9ti3achxa8hbani2adhvaqhlathmb0i0athxapijal"
    s = s & vbLf
    s = s & "Argyll and Bute|fzhrfkhmfhh2fngtfyh1fzhr,e5ghebgydrhadwgndfgzdigfdqgadrgie3g3e5gh,erfuefgke8gje7g7ekfzeeg0effsevfeerfu,cpegcie9cye4cpeg,eadwefe6ewebezeleuekerepeweqepeveleqdsf1doetdweweaepdzeoecebdse5dqdxe4dreadw,grdtgxdsh1e1gse4gwedgiepgvevgzg3gjfngmfxghfwgof8ghfjgdfdgffygafxg9gcfzfvg2g8fvg0fughfngdflfxgdf0fjfvfeftfmgmfah3f4hsf8i0eti8eygzfdgff3goezglf5g4exg7f5fsewg3f8fmf9faf3fgfaf2f4f3f5eufdeqf7eqfdehftegg3e2fueefieefge9fdedffe5fre2fge4fndtgrdt"
    s = s & vbLf
    s = s & "Shetland Islands|n40tmz1hn915ne1inm1bng1jnj1mnc1nni1wn920ng2ana2fn539mz33n61zn224mw1yn023mt2amq1zmi22me1ums1rmt1vmw1qn01un61mmy1jmu16mj17mp0ymy14ms10mw0sn30un40on40t,nj0dno0enp0nnk0mnn13nh16nc0qnh0rnj0d,o307nz0knq0jnw00nv07o000o307"
    s = s & vbLf
    s = s & "West Sussex|pkvvpiwdpcwfp5wvo4x1o2x7nux2nrwonzw4p7vspkvv"
    s = s & vbLf
    s = s & "Northamptonshire|orr7oxrjojs8ocs6obsenwsnnvsznrssn6t3n3ssn8sqn2sinbrsnwrknxrdo6rdomqyorr7"
    s = s & vbLf
    s = s & "Warwickshire|nbrsn7semjt6mjsylwsilys6m3rsm9rxmorvmvrmmfrnm8r5mhr5mlqtmnr4nbrs"
    s = s & vbLf
    s = s & "Oxfordshire|nht0nlt8nhtrnwu0nsuanvupnpuun3uimjummctsmgt3mnt5n2sin8sqn3ssn6t3nht0"
    s = s & vbLf
    s = s & "Luton|optjootbottaowtjoptj"
    s = s & vbLf
    s = s & "Hillingdon|osuaoquuomudosua"
    s = s & vbLf
    s = s & "Kingston upon Thames|p3uwoyv9p3uw"
    s = s & vbLf
    s = s & "Surrey|opuuoyv9p3v3pavdpjv8pnvvp7vsojw2o4w1nzvno6vio4v8oluropuu"
    s = s & vbLf
    s = s & "Swindon|meu3mluom9utm4ujmeu3"
    s = s & vbLf
    s = s & "Wiltshire|mau5m4unmbutmluomrv6movimdvjmkwem4walmwgl5vzldvgl6v6l7uqlbuflpu5m1u7m6u1mau5"
    s = s & vbLf
    s = s & "Isle of Wight|nix9ndxmn5xommxgn3x2nix9"
    s = s & vbLf
    s = s & "Portsmouth|nowtnix1niwtnowt"
    s = s & vbLf
    s = s & "Peterborough|pgqvpfr3p0rdonr6ooqxpgqv"
    s = s & vbLf
    s = s & "Leicester|ngr6ndqwnkqzngr6"
    s = s & vbLf
    s = s & "Rutland|omqyo6rdo1qpohqlorqsomqy"
    s = s & vbLf
    s = s & "Nottingham|ncq6n9pyndprnhq1ncq6"
    s = s & vbLf
    s = s & "Nottinghamshire|o2o9o3ozocozo5p7o9plnpqen9qhn3panbp7niofnto5o2o9"
    s = s & vbLf
    s = s & "Hackney|piuipdulpdugpiui"
    s = s & vbLf
    s = s & "Haringey|phucp8ugphuc"
    s = s & vbLf
    s = s & "Harrow|p1ucouuiosuaozu8p1uc"
    s = s & vbLf
    s = s & "Lambeth|peuypauzpcunpeuy"
    s = s & vbLf
    s = s & "Lewisham|piuppjuzpfuxpiup"
    s = s & vbLf
    s = s & "Newham|poujpmuppiuipouj"
    s = s & vbLf
    s = s & "Southwark|pfunpeuypfun"
    s = s & vbLf
    s = s & "Eilean Siar|btbac2bibsbgc4bmc0bubtbuc0c1buc5c1cbbtcbbnbubobdbtba,c4ahcdakc3ajc9arbwauc8auc7aybhaoblagbrajc5adc4ah,dz86do8ke28ie28ndl8odn8wd792dl90dp98dc9adi9gdb9md69id79md19cd995d295cx9cd49qcv9ocy9wcr9wcia8c99wcs9oca9ecm96cd98cf93ca91ce8lcn8ncr90cq8qd18qct8fdu7odz86"
    s = s & vbLf
    s = s & "Moyle|eej0e3j8dxisdeipdcige5iie8iyeej0"
    s = s & vbLf
    s = s & "Warrington|kwo8l0oikroqkkobkwo8"
    s = s & vbLf
    s = s & "Herefordshire|kmrykos8kzs6l5ssl5szkxt1l0tdkltnk6t9jztajpsmk4rskis1kmry"
    s = s & vbLf
    s = s & "Worcestershire|lirnm3rslwsim9som2sum4t0lkt2liswlct5l5szkzs6kos8kmrykxrylarklirn"
    s = s & vbLf
    s = s & "Staffordshire|mlqsmfr5m2r5lxqulkqzlfr5lkr9lirnlarkl8r2ldqul2qcl4q5kzq3l8pilcphlhpxlmpxlfpdlkp6lwp2m6p9maprm3q2mjqbmdqnmlqs"
    s = s & vbLf
    s = s & "Stoke-on-Trent|lcphllpylfpvlcph"
    s = s & vbLf
    s = s & "Shropshire|l2qckkqlkzr1l7qlldqul7rskis1k8rrjtrwjkrojkrijzr9jqrak0qnjoqfjsq1jzpwkcq3kgpvl4pskzq3l4q5l2qc"
    s = s & vbLf
    s = s & "Kent|qsv1qwuyqyv4rdv6s8v2s4vtrjw4rawmq5vxpnvvpnvdpyurqhuqqdv7qnvaqsv1"
    s = s & vbLf
    s = s & "Newcastle upon Tyne|mgizmrj9mojcmaj6mgiz"
    s = s & vbLf
    s = s & "North Tyneside|mwj7mrj9mgizmtiymwj7"
    s = s & vbLf
    s = s & "South Tyneside|n0jhmojcmwj7n0jh"
    s = s & vbLf
    s = s & "Sunderland|n0jhmwjumpjumnjgn0jh"
    s = s & vbLf
    s = s & "Gateshead|mojcmljkm3jhmaj6mojc"
    s = s & vbLf
    s = s & "Knowsley|kao5kaopk2o5kao5"
    s = s & vbLf
    s = s & "Sefton|k5o1juo6jrnxk1nfjwnzk5o1"
    s = s & vbLf
    s = s & "Liverpool|k6oojuo6k4o8k6oo"
    s = s & vbLf
    s = s & "Merseyside|keo3krockkobkjoikcofkeo3"
    s = s & vbLf
    s = s & "Blackpool|jwnbjwmpk1mzjwnb"
    s = s & vbLf
    s = s & "Kirklees|mlngmknvm5o2lsnqmcnamlng"
    s = s & vbLf
    s = s & "Calderdale|lumwmanglrnnlindlumw"
    s = s & vbLf
    s = s & "Bradford|mbmsmin6m9nclvmrm1mlmbms"
    s = s & vbLf
    s = s & "Leeds|n3ncmlngmbmsn1mnn3nc"
    s = s & vbLf
    s = s & "Wakefield|n8nqn3nvmknvminmmlngn5ncnanfn8nq"
    s = s & vbLf
    s = s & "Salford|l6o0l9o7kzodkunzl6o0"
    s = s & vbLf
    s = s & "Wigan|krnskwo8krockeo3kjnskrns"
    s = s & vbLf
    s = s & "Bolton|l4nol6o0kunzkrnsl4no"
    s = s & vbLf
    s = s & "Bury|lbnql8o3l4nolanklbnq"
    s = s & vbLf
    s = s & "Rochdale|lrnnlho1lcnylenklqnilrnn"
    s = s & vbLf
    s = s & "Oldham|m0o0luo7lmo3lfo7ljnwlunqm0o0"
    s = s & vbLf
    s = s & "Tameside|luo7lsoeleoblmo3luo7"
    s = s & vbLf
    s = s & "Stockport|lsoelioplbomleoblsoe"
    s = s & vbLf
    s = s & "Manchester|lho1laonl8o3lho1"
    s = s & vbLf
    s = s & "Trafford|l7o9l8okkyohl7o9"
    s = s & vbLf
    s = s & "Rotherham|ngoincosn0ormxoan7o7ngoi"
    s = s & vbLf
    s = s & "Sheffield|mxoemxoomjorm5o2mto7mxoe"
    s = s & vbLf
    s = s & "Barnsley|n1nun4o2mxoemto7m5o2mmnrn1nu"
    s = s & vbLf
    s = s & "Doncaster|nxnrnnofngoin2o6n1nunbnonsnlnxnr"
    s = s & vbLf
    s = s & "Birmingham|m8r5m8roltrslrrim8r5"
    s = s & vbLf
    s = s & "Sandwell|lzr8lvrilnrflpr6lzr8"
    s = s & vbLf
    s = s & "Dudley|lor7lrrllirnlhrelor7"
    s = s & vbLf
    s = s & "Wolverhampton|lpr0lir9lhr2lpr0"
    s = s & vbLf
    s = s & "Walsall|m3r5lqr8lpr0lxqum3r5"
    s = s & vbLf
    s = s & "Solihull|mirlmhrwm4rsm7rfmirl"
    s = s & vbLf
    s = s & "Coventry|mhrwmirlmurmmtrumhrw"
    s = s & vbLf
    s = s & "Central Bedfordshire|p9stootboltoo9tcodssotstoxsgpaslp9st"
    s = s & vbLf
    s = s & "Bedford|p2seotstolssodskocs6ojs8oos1p2se"
    s = s & vbLf
    s = s & "Reading|nqutnkuynjupnqut"
    s = s & vbLf
    s = s & "West Berkshire|njupnmv5mrv8mlumn3uinjup"
    s = s & vbLf
    s = s & "Wokingham|nyujnyv6nmv5nkuynyuj"
    s = s & vbLf
    s = s & "Bracknell Forest|o8v4nyv6nzuso9uwo8v4"
    s = s & vbLf
    s = s & "Royal Borough of Windsor and Maidenhead|ocupoguuo8v4o9uwnzusnyujo8uhocup"
    s = s & vbLf
    s = s & "Slough|oluroguuoculolur"
    s = s & vbLf
    s = s & "Barnet|p8u4p5uiozu8p8u4"
    s = s & vbLf
    s = s & "Cheshire East|l8oklioplsojlup2lkp6l0pvkqpwklpgl1ozkvool0oil8ok"
    s = s & vbLf
    s = s & "Cheshire West and Chester|knptkapsjtorkvool1ozklpgknpt"
    s = s & vbLf
    s = s & "Halton|kjoikroqkdorkiolkbomkjoi"
    s = s & vbLf
    MapData_gb = Left$(s, Len(s) - 1)
End Function

Private Function MapData_ca() As String
    Dim s As String
    s = s & "1280|1295"
    s = s & vbLf
    s = s & "Manitoba|kymtigqbigtmfytmfpk2ilk2iikwiul4irlmiul4j9l6jjmdjdmrk6mgkymt"
    s = s & vbLf
    s = s & "Saskatchewan|fytmchtmchk2fpk2fytm"
    s = s & vbLf
    s = s & "Alberta|chtmautmahs98ipp8gk2chk2chtm"
    s = s & vbLf
    s = s & "British Columbia|5as069sg73tw71u76etu6ite68to62t85tt960t15lsv5lsm5asn5hs857sd52s35as0,3ppx3yqw3eq23ppx,4zq04yqi4zq64wqg4rq54tpv4zq0,38p53kp93gpn3rp53kq038po38p5,autm77tm76t071ta6tt271t06xsm6qsz6isp6psb6fsh6iry6esd69s466sd5xs766s567rs5zs65urt5ms15brq5lrl5brl5grc5sr95hra5ir45crh5ara5kqq5rr15nqa5eqr5aqi53qr58q852qa4upo5apy4wpl50p94qpt4epb4np248oy49oq4gp04aop4hoq4nnz4inv4eoe4enh3pn12fkg28k91xke1fl10sk28gk28ippahs9autm"
    s = s & vbLf
    s = s & "Nunavut|nzpyo9qenpq4nzpy,ori0omipogi7ori0,nphinrhqn2i7n5hknphi,mcf1mkfjmpfbnpg0nwgfnqglo6ghohgto3h2njgvnbgfmfhdm9gslogzm2gim2femcf1,msern8f6mvf2mser,qud2r7dbqqdaqnd2qud2,qbcuqkd0qidkpqdsptczqbcu,oobjotbnojbto7bnoobj,hkbqiecfhwcqgqcch5bzh2brhbbvhabhhkbq,ilk2fpk2fpgecwfxc7fbbhfa87d486bs9lccajcfawcsadczafdabqdecgd4dadrdcdyd1dvdlekdcd1dwd0e8ckdvcvdccudfczcycwe0cbepd3f4czfmdegxdeh6dah2d1hmdgh0cshycuhtd4i5cvhxdli2dtiadoiddzhxdyi9eai2e2ife0ibd2j6ckizc7inchitbzj3bvizc4j5bui7bmhwbai7axhvaphwaaiaa9i5a0io9rif9pj19vjaanjwb8jkb6jqbdjcbokebvjybykccdkfcxksc1lbcflfcul6cvl6d5lidwlxdom9cimmchmhcbmqc8mcc0mabinnbpn8bso0c3npcdo1cknhcro1dknye0n4ekmze3mte8mkdymge4mpe1n2eplteem7eqlkfgknewjxewlrfllcgfkqgnkmgdkfgxj0gfj2gpjogvjjh0jsguk7h4k9hfjjhmjrhtjhhsjji7j7i0jei5j2idj7ikivixilk2,9qbp9mbechbech8td196d69wdl9td98he88uera1enagg3b8g5bkf3bnf7c5flbtfsc3fccfegcceic6dxc3dubtdkc8cwchb6cqb2c3a2c09qbp,en8ied8xdo8def84en8i,"
    s = s & "oe84pl8bq48woq90o78io785oe84,lw81ml85lu90ly9nmlaalsajmjacmnajmp9ym49nmc9fmv9nmk9emr9bmb99m98vmy90md8on38tmh8inx86og90nz9goc98o59rog9eoo9joh9dom98on9goy9fou9op59rp09ipg9vp09gpr9jp59api90qh98qj9hpz9sqg9lq79wqj9jqv9lqu9tqe9xqp9yqjadr29uqua6qvacr4a1r0ahr9a8r7ajrj9ys4aargaorpaorjavsbagrsb1s3axrybds6ausmamsdazssapt9ayshbdt4b8skbptbb4tmbbtqbmskbstwc0swc0tcc2szc2t6c3sycathc8t5catgcgstcdtccjt0cltwcqtfcwu2d0u0dbu7czu6dgu9d5ufdhued7uod4uidfusdav0dqundpuzdrupdzvddrv2e5v7e9vee0vfebvhe1vne8vqdyvye4w2ecvpebw0ejvfekvteuvcervnexvfeyvjf7v6exv6ftuvfdurfnumffutfbujfduof3udf2uueku7ewueeju6ertrebthedtnemtdeftpext1eptdestdfbtof6twfxtwfpu3g0uafvuag6ujg7ubgcupgkurh8uggruqhjughguihutxh5tyhhtegtthh5szgtu7i5u6ift5i4sthos4hhs7hbs0hfrph3s2gyrmgvrqgorkgsr7gdr8g0qxgbqpftqogaq8g2q9gapvgfpcg8p8fzplfbq8fjqefzqhfnq6fgr6fcqreqrodrrdcxqzcrr2cjqycpqkcfqoc8pwcjpwc8qbc6pwbsq3bopobpprbgpibmphb8oyatopb1p2bgnubao6bnncb4nvbgnoblm8b"
    s = s & "elwb6lzaxleb6kyaxkpaglqajkka7kk99l18flw81,gk80gt87hn82hg8dhn8hh48whl8thm94hw90hz9ahr9dhv9thf9zh69qhaa2h0aafe91fp8pfy91gc90gb8rgh8uga8lgl8mfu8dgb8fg185gk80,jf7ukf81jo90is8zj499iw9oig9oi887io88id7zim7ujf7u,ez6tes71ei6xeq6oez6t,ir6jj46tj37chv72i26pir6j,ex5nfa5teq5wem5oex5n,h55mhg5rhc6ehl6pha6mhb71gc70gi6ug76ogx6ffc6jfp6gfl6ag46cfo5tgj6agq67gf62gq61g35rgn5mgv5uh55m,ch76ch6lcx6kch6acr65ch5rct5hd35jd365df67da6ddn69dq6hdu64eb6be370ch76,if5bj85jj45ujy5lkc5rjy5skt5xjv5ykg64k26bki66ku6dkm6jky6ol16glw6qmx6co36dop6nod70ot75of73og7fnt7jn574n57fmu7hmj7bmg7hmc7bl47hl475kr7gk47bk775jx7dji6vjo6bja5vic5zil5wi45tia5nhq5jhz5jhs5cif5b,ke4rkm53k14yke4r,eh4yeq55ed56e14oeh4y,ic4nja4qi44wi04pic4n,hr3uik44ic49ik4eho4mhe4fhr4chc49h53shr3u,f13afg3ofu3igi3tgw4jek45ei3zf240ev3wf63tes3leh3rem3ke93keb3af13a,gq2mgy2ngz30gf2sgq2m,je1kl42ml22dlg2clb2mlr2slj34m931mk3clq3jlh3wlf3il93lld3yl03xkz4bki3xkp4bjd43jv3yj73xiz3sja3s"
    s = s & "is3lkd3djg3dk238ja35if3ci734is2wi630hs2mir2qil2miv2khu2fic2fi327j029ib1xj91riu1jje1k,sp00u206t40fup06v709v10cve0hv80lw50ruu18su18tx1esk1rup1isp2es828si2jrm2isd2ms02rs42wqv2tqm2ur72wr835pb39qr3doz3ipg3kp83spv3jqn3qqp3xpv40qj45ps49qb4cq64hp84gpg4sp251o851nr4qo251no52ou54oy5gpb5apa5qo462o85tng5hno5tn65jn95umj5omr5xlz5ulw5mlu5vli5nlk5vl65ul45hl35ukn5ol458lw56lg50l84kly4lm74ymr52n550n04xnl4fn24umm4vmr4omd4lmt4jm94imx4amk4amo3xmc4dm04dm644lj4clr3umi3nnl3yn83qny3jmn3jn73jly2xmf2slx2olx2gn02hnt32ob33on2zny2ynz2rn92fpy1yoz1ypt1goq1oou1wo725na28nu20n81zn028m329lu26ma1vnl1om81tlj26kr1wmn1lkl1uke1oky1mkk1jll1ekc1jkp1ajq19la0vmp12ls0tmd0kou15ng0nny0jnm0eob0inx09p40eod07pe06q70gq20lqe0gpp02rj0dr306rd01s807ry03s401sp00"
    s = s & vbLf
    s = s & "Northwest Territories|86bs87d4bhfac7fbcwfxfpgefpk26xk26mj85pje5lis4qi74egr3efx3iew2zew2wdz1ydz1ucc2dck21c229c623bz2nbv2mbm2xbs2qc44kb54mbd3bc131ce39cj32ce3fcf3ac73obw3xbt3vc03zbq42c54abn4vbf4vbo5fb758av69bz6lbe6dbe6mb96ubo6oby73bw79bj86bs,ch99chbe9mbe9tbp9kbl9ibca2b7bwb5avas9eau94aiaga297a79d9x8u9z9793an8gaw8oan96b98sbz91bs9hc795ch99,7t7f8n7q8k7w9i7qac8d8d9f87a377ag6t9x639o6x846j7m7t7f,9e62966j8p6j9e62,ch6lcg77bi7kap7bc36uax70b56oau6nag739e6tah6g9k6jaj6a9r68a060al61a35xai5qaw60bh61by6lch6l,a04wab519w57a45k9m5x985u9b5h8v5q915w8t648k5w8i6b8a6c84607x6978648s51a04w,aq4fb14mam4naf4haq4f,ch4dc44kcg4nce4vbm51b64tb74ich4d,ch3ucc47b545ch3u"
    s = s & vbLf
    s = s & "Yukon|1ucc1ydz2wdz2zew3iew3dfw4egr4qi75lis5pjf6mj86xk20sk20sjs00jt00bp1ucc"
    s = s & vbLf
    s = s & "Ontario|oqrxopuyoyvrq0woqpwiqtwwptyap1yaoxz0nhzznaznnoybniwtmwvrl6u8ksuik6uajyugjctyinttigqbkzmslhnjmho4mdoemio5nmo9nmq6nyqrnsquobr9o5ruoerloqrx"
    s = s & vbLf
    s = s & "Québec|tuuhtbuht5uzsvuys7wwqox3rovrscvctatxu3tfurtjuuu4uguhu8uatuuh,uxssvwtjv5tauxss,urjtumkfuvkxuml0v6l5utlqv5m1uwn6v9o3v0orujogubontvo4twontmoctqoptgp9ttpstnq8ttqgu0q4u1qwurrdv5q9v3r0xrr0xrrix4rnwjsktzsispuds5u3soudsluos2vjqtwlqzwsqtwwqpwiq7wrp2vxopuyoqrep0rqoxr8p6qsoxp4onoppfo6pyn6pqlup4l9pok0pik0pjjcp9jepkiqpai3pkhtqqi8r3hxrii8rgihroigrniprxiorxj2sij4sljdsrj4sqk0s5k0sqk6ssl1smkwsgl5t8l4t8lpstm0tdlbthlvu0l2u5liu6l0ugkwuckiulkmudkburjt"
    s = s & vbLf
    s = s & "New Brunswick|uyw8urwguow5uowju8wwu6wotzx1tmwytgvat9v1syv3t8uju0ufubutununufvaunvauyw8"
    s = s & vbLf
    s = s & "Nova Scotia|uvwduzw8vlwkvtwbw7wuv4xcv4xkuvxgudyfu4y2u8xgu3xluswsuxx3v8wsulwtuvwd,wevcwfvzw4whwhvxwowaw2wmvzw6wevc"
    s = s & vbLf
    s = s & "Newfoundland and Labrador|y8rcyfrey5rkybrtxut5y5smy4styfssy5t9yhtcyjt5ygtkytt5ytteyzt7z7tdyxu5zftyz1uaz5uwzhuezcvoz6v6yxviyzulygvhy7vdyqury5uyyaujxvuwwvutxau1wwu0x8thxftnxataxit8xns5y8rc,urjtunk3uujyuyklv8kpuykxvbkwvgl7v5ljvklev9ltvllnvilvvqltvum5vkm9w1mlvwn0vjmuvwn1vrnaw1ncwbnxwgnqwbofwoo4wmonwxo7wuofwzo9x1ojxnorwrp8x8p3wjpow8pfwkppwfpxxhp7xbp2xqpcxnpry0pgy7poybqgy0qiycqtxtrixrr0v3r0v5q9urrdu1qwu0q4ttqgtnq8ttpstgp9tqoptmoctwontvo4ubonujogv0orv9o3uwn6v5m1utlqv6l5uml0uvkxumkfurjt"
    s = s & vbLf
    s = s & "Prince Edward Island|vsvtvhw9vevyv5w1utvmuzvav0vtvsvt"
    s = s & vbLf
    MapData_ca = Left$(s, Len(s) - 1)
End Function

Private Function MapData_au() As String
    Dim s As String
    s = s & "1115|1295"
    s = s & vbLf
    s = s & "Macquarie Island|utzsuszzutzs"
    s = s & vbLf
    s = s & "Jervis Bay Territory|pakipdkhpaki"
    s = s & vbLf
    s = s & "Northern Territory|fy3jg33mfy3xg43zfp3yfr3mfy3j,bp1rbv21bh21bn1obp1r,bs1mca1pcb1jch1rc325bs1xbs1m,gt5sgtd9asd9as4gax4rax4fb84qb84fbg4eb84dbb47b141be3bbo39bj2xbs2nbx2qbu2ic22pc02icb28cf2fcz2bd22hd32bdb2ad41scn1ncs1icx1qd11hd91sdf1odt23e31ze929en25ey2fff20f92cfi28fi2kfv24fx2eg52gfs2tfx2zfs36fp38fp30ff37fe3jfj3iff3xf24cfy5bg558gt5s"
    s = s & vbLf
    s = s & "Western Australia|as4gashr9ni78ri87kit74jj4rji4cjz3zjx3dkg22k81tjx1fjs1ej71nja1vj01wht1ggu1afp0uew0qea06dd09d90bdk0bd90gdp0ndo0ecv0kdf0nd70sdm0wdi0wd40bc00pa20u9x0tah0yah169z2m8x2o9338913j8s3y8q458h4h8k5i855z7a6c71676c6n5z6p5o756m75657d6b7e60725r785p765h7c5p7d5j815o7p5m7x577r5c7o4z7w4x7v4r884z804o834j8e4o874c8i478i3y8j498l438p4a8t468s3p8z3y943p963y9d3k9q3qaa4ca54ya74pab4vad4eas4g"
    s = s & vbLf
    s = s & "Australian Capital Territory|ofkno5l2o2kmoakhofkn"
    s = s & vbLf
    s = s & "New South Wales|pckgoxl8oumcnmlsngl6myl7mxlclul1lil2lcl9kkknkek7k1k1jvk6jjjoiujmiufmo6fmoifap2f9pkffpsfrq7fkq6f9qjf1qyf4r9ezrafiquhlqkicppj7pqjjpek0pckg"
    s = s & vbLf
    s = s & "South Australia|gkkugul3ggl8ful3gkku,iujlitmsimmsi1m6hzlghfkthylchikuhqkxhqkogwkvh4knh7k7gvjognkhg1kkg6kaggkbggjpgsjagpizguivgoiegoisgbjbffk0fgkdewk2eyjxf5k2ezjlemixe9itebife1ifdxi3cyi1c8hlashrasd9iud9iujl"
    s = s & vbLf
    s = s & "Victoria|oumcoimkndmqmrnamcnbmdngmindmgnnlrn6ltmxlhn5lan0llmvlhmnl3mulamzkjnfjun1j3n2itmsitjkjojqjvk7k1k1kek7kkknlcl9lil2lul1mxlcmyl7ngl6nmlsoumc"
    s = s & vbLf
    s = s & "Queensland|r2c9qxd3qwcmr2c9,r8eyqyf4qjf1q6f9q7fkpsfrpkffp2f9oifao6fmiufmiud9gtd9gt5shi62hn6ei66piq6hja4nj82yji2rj82mje27ji29jl1djt16k11gk322kc26k82gkg2okf2wkj2ukp44l63wla47lr4ils5pm164m561md7mmy81n57znb8dne8ao18po58xny8yoj9qonahoqaeowalowa7paalp8acpdagpfbapwbrq2bpqlcmqtcpqsd0r0d7qwe7r8ey"
    s = s & vbLf
    s = s & "Tasmania|ldowmkp9niownooznrq2nnpvngqcnjqvnaqqneqmn7qkn5qqn1qin1qwmuqsmtr6m7r4m5qzmcqym2qxlpqdlnq2luqblwq6lcpgldow"
    s = s & vbLf
    MapData_au = Left$(s, Len(s) - 1)
End Function

Private Function MapData_br() As String
    Dim s As String
    s = s & "1295|1155"
    s = s & vbLf
    s = s & "Goiás|m5evmaezm4fqmeg5meggm6gmlxgflwgplmgplnhelahjl7h3klh2kihckjhilahjl6hwlfibl4iolbislbj6ktjijzjejnjnjjjjiwjpigkdgujogyjhgpjeglijh2hxh0hqhnhbhugti9gligfmiwemj2ekiyeyjmf8jyeqk5fck8f5kmf3l0fbl0f4l4fam5ev"
    s = s & vbLf
    s = s & "São Paulo|n9mrnsmznan8ncnjmtnrmsnxmgnvm3o3m1nykqowkop5kkowkaoxkaomjpomjrocjgnyjfngj6n6ijn7himugmn0him5hwl9iskljrkrjrl0jykwk1l5k3kwl6krlckyljlxlxlzlsmom1mvm2n4min4mkmwn9mr"
    s = s & vbLf
    s = s & "Pernambuco|v6ajv9avuzbouabntubztjc1swbmsjc0sbbls7bqrmbcqlc5qebmq1biqnb0qlafreaeruass5alsiastbabtiait8awtjb5tyasunamupahv6aj"
    s = s & vbLf
    s = s & "Acre|5qcf5vci5jcr4bdh3pdc2pde2sc326ck1gck1dc60nc20ubq0eb701ae08ad06a72xb15qcf"
    s = s & vbLf
    s = s & "Amazonas|c345c64vci59dr64e466ce9ucoadccbj9tbh9nbm8zay8dax80b97wbp7dbq75c371by6lc763c25qcf2xb106a70p9o0n9c0w8k1p822g7y2l7r387v3o5b3i4r354h363u3w3t3s3h3c3h3b2x4o2x4n2o4v2w592l5i2x5j3d5p3c663q6q3j6r3t733f7o337p37802q8o2j912r8y30983o944c9c4u964z9p5h9w5i9y4ya74ral51ax4wb546c345"
    s = s & vbLf
    s = s & "Maranhão|pn6mpk6yp476oq7tow8lon8yov9kos9uny9vndafmranmcbomic4mdctm2cpltcclwc5lhbrlobalyb8lyawljaykya9l79ol58vkh8lk58ql283lh7jmc57mh5fmk59ml5gmt5emr5mmw5fmv5rn85ina5uni5vna67ne6cnk63nn69ne6hna72nl6rnn6fnv6bnn6nnr6pnz6fod6foe69pc6opn6m"
    s = s & vbLf
    s = s & "Pará|i64si456hm5jhx4vi64s,j24gkg4kk857k05ak35ijy5ek25jjs5hjn5pji5kjb5uiz5riy5kiw5tio5sii59ir57ii56ik4sip4wil4nj24g,jj43j54diu48jj43,fc2bfd2vgf3bh552hm5ahk5hgz5nhc5lhe5qih53ie59im5rih5yio5uit61j65uja62j95wjh5zjm5tjf6jjz5njx5vk85hke5pkd5ekw4tl850l64tlf50lh4wlh52lk4wll53lo4xlq54lv52lq56lz52m259m653m45bma59m463lh7jl283k58qkm8xkk98k79tjsa1jpb8iycfdqc2d3bjd2b3cfa0e466dr64c74wc039cd3aci31cr33dh2oee2te92hee29el2df727fc2b"
    s = s & vbLf
    s = s & "Rondônia|9wbj9zddatdeb6dib9dpb3dxbbejalfkacfe9pfh9if58zf18qeq7oel77e76xdp6wcb5qcf63c26lc771by75c37dbq7wbp80b98dax8zay9hbk9wbj"
    s = s & vbLf
    s = s & "Tocantins|mdctmhcxm3d6lvdnm9dwm4e0mae5m2eam7eom3ewl4fal0f4l0fbkmf3k8f5k5fcjyeqjnf8iyeyj1ejioevikdtiod3j3c0jpb8jsa1kg9kkm8yk68qkc8ll58vl79okya9ljaylyawlyb8lobalhbrlwc5ltccm2cpmdct"
    s = s & vbLf
    s = s & "Distrito Federal|lahjkjhiklh2l7h3lahj"
    s = s & vbLf
    s = s & "Mato Grosso do Sul|gpj5gqjfgyjhgujoiak8idkvhwl9h9migan6fwo1fro4fgnwevo2ehmoe1mhdomocsmhcxlkcnkxcwkrcokkd7jbczixd7j3drike9ihf0ivfhiqfvitg7iifzj3gpj5"
    s = s & vbLf
    s = s & "Minas Gerais|qyj4qej3qij9q7jdqejsq4juqdk2qckcq1kypnl2pam7ommio3mhmtmymkmwmin4m2n5m1mvltmrlxlzljlxlckyl6krk3kwk1l5jykwjrl0jqkrisklidkvidkciwjpjjjjjnjnjzjektjilbj6lbisl4iolfial6hwlahjlohdlmgqlwgplxgfmbgkmagvnog2o3g4o5ggolgdpggtpogrq2haqgh8r6hiqnikqyj4"
    s = s & vbLf
    s = s & "Mato Grosso|iycfikdrimeqirexidgbi7gnhuguhnhbh4hmgqi7gkitgpj5fzj3g7iifvitfhiqf0iveaihdrikd7j3cgiicihqb2hpazh2apgraygqavftalfkbbejb3dxb9doatde9zdd9wbjccbjcoadd2b3d3bjdqc2iycf"
    s = s & vbLf
    s = s & "Rio Grande do Sul|jdsgiktvhiushhuii5u7i8twidtxidtqiltliktbiptdint5iftdi4t0i3t6iatai5tni2tji0twhlu3hdujhhush2vkggw3gcvmgov8g5uoezu1eptpedtwedtndpt3ddt8d3t5egroemroekrjg2qngqqlhzr0inrojcrrj0sfjdsg"
    s = s & vbLf
    s = s & "Paraná|kop5kkp9kmp4kdp3kdpak5p6kgpdk4plkappjjpwiopqikpwi6pyi1qag8pxg1pefvpaflpgfhpafpo6gan6gsmwhhmuijn7j6n6jfngjgnyjrocjpomkaomkaoxkkowkop5"
    s = s & vbLf
    s = s & "Santa Catarina|kappk7pwk3pskdqok8rjk4rrk2rmk3rvjdsgj0sfjcrrinrohzr0gqqlg3qog8pxi1qai6pyikpwiopqjjpwkapp"
    s = s & vbLf
    s = s & "Ceará|tb8bsx8ism96s99hs4a2saacryasreaeqoafqs9yqj9tq588q97wpy76q26qr46osc7etb8b"
    s = s & vbLf
    s = s & "Piauí|q46tpy76q97wq588qj9tqs9yqkagqnb0pnbxp1c7odbzo2c3o6cgo0cxnadamvd7mdcpmic4mcbomqaondafny9vos9uov9kon8yow8loq7tp476pk6ypn6mq46t"
    s = s & vbLf
    s = s & "Alagoas|uzboujcaucc8ugcctzcztjcjsjc0swbmtkc1uabnuzbo"
    s = s & vbLf
    s = s & "Bahia|sjc0swcnsvd3sidasvdtt8drsgezsaf1s5eos2ewrzets5exrtfirwfgrxfprsfmrvfzrzfrrvges1hdrrigrsiwrdjeqzj5qminqpi8qxi6qwhzr8hlqyhcq2hapogrpggtolgdo2gfo3g4nrg1m9gvmeg5m4fqmaezm2ehm9dwlvdnm3d6micumvd7nadao0cxo6cgo2c3odbzp1c7pnbxq1biqebmqlc5rmbcs7bqsbblsjc0"
    s = s & vbLf
    s = s & "Espírito Santo|qyj4rdjerakgqcluprlppnl2q1kyqdk9q4juqejsq7jdqij9qej3qyj4"
    s = s & vbLf
    s = s & "Paraíba|v49ov9ajupahunamtyastkb5t8awtiaitbabsnars5alsaacs4a0sb9ksm9ptc9at39tto9wtqa2tz9iv49o"
    s = s & vbLf
    s = s & "Rio de Janeiro|qcluqcmfpkmvpin8opn8oomzoin1okn8nynbo5n7nnn6ndncngnjn8nfnan8nsn0n9mrp9m7pelkpmlfprlpqclu"
    s = s & vbLf
    s = s & "Rio Grande do Norte|v49otz9itqa2to9wt39ttc9asm9ps89lsx8itb8btv8kup8lv49o"
    s = s & vbLf
    s = s & "Sergipe|tzcztedhtadetedjt9dqt8djt6dssvdtsidasvd3spc6tjcjtzcz"
    s = s & vbLf
    s = s & "Roraima|c039c345b546ax4wal51a74r9y4y9w5i9p5h964z9c4u944c983o8y30912r8j2j8i2d7y2b7u1e7c0t7v0y7y158i138v1e8z109x0uan0dal02b201b706b20mbf0qbk13ba1eb92dbf2wc039"
    s = s & vbLf
    s = s & "Amapá|hm5ah552gf3bfd2vfc2bfu2lg52egt2jhw0vi014hx0oi60xi71cia15ij2nj62xj938ii47i34ehm5a"
    s = s & vbLf
    MapData_br = Left$(s, Len(s) - 1)
End Function

Private Function MapData_in() As String
    Dim s As String
    s = s & "1228|1295"
    s = s & vbLf
    s = s & "Chandigarh|a45wa3619z5xa45w"
    s = s & vbLf
    s = s & "Delhi|al8aaq8qa78qaa8cal8a"
    s = s & vbLf
    s = s & "Himachal Pradesh|by3qc143cd4fcd59co5hbv59bg5fb65wba68b16eal6aah609x5n9x5d9l539e58914f8o4a8q42923v8y389t2uar3ab634bj3mby3fbu3rby3q"
    s = s & vbLf
    s = s & "Haryana|b16eaf7gal89aa8ca58naw8uay9gab9sa6939u9f9j959k9b9d9c9f9l969l949899968q8m8g7t837u7t7m7k7q7h7l7g6y846z8a7f8j7494779f729f6p9s6sa06da86fa45pal6ab16e"
    s = s & vbLf
    s = s & "Jammu and Kashmir|by3qbu3rby3fbj3mb634ar3a9t2u8y38933m8l407n3s7n3c783f77356u2w712i6t27751x6r1u6u1n6l1d6s12790x8x1997119y0yae0hba00bk00bi0abv13cn1hcd1scf2gcs2vd42xd236d93hcm3ycc3lby3q"
    s = s & vbLf
    s = s & "Andhra Pradesh|e6l0emlceplpezlpf1m6fkm6gklugpl9gxlmh4ldhdlfhdl3i2khiekwipkxjbkgjfkjinljgmn0ghn8gmn9gjnofuo0fenyf1ooewodesoremoie6osdwpje2q7dwqne6rhe0r8dxrfe5rkdwrhdlrvd8rqcvs3cds3bysmbsscc2sbc6rtbyrrbyrfblrcbgqyaxraair0air7abr7a7qpasr1aqqrawqja8qla9qba1q4a2pjaepnaiphabp0aeokavogazo0annuavnlasmvb5mgatmdb2lzaxlebekub8klbdk9bpkbbvk1bwjjcgjpcojxdmjwdtk4drkve6l0"
    s = s & vbLf
    s = s & "Kerala|9ott9gu09tu89puea0ud9zupa7uxa6viabvmakvhaovnakwfatwlajx5aoxrahy29tx99yx59sx89gvz9lwi9rwh9evs9gvm8vu78etj8ht888td7usg8bsn8nt79ott"
    s = s & vbLf
    s = s & "Orissa|lngmm2h0m8gymkhdm5hilvhtlvifm2iilcjel1j7lajfk7jtkcjkk7jjjtk2jzjtk5jsk2jxkdjsj2kmiwkwiekwi2khhwkkhpkohtkuhdl3hdlfh4ldgxlmgpl9gklufhm5fnlkggkqg8jofzjfg4j9gjjmh0jlgzjegojbglibgyhyhjhzhshphzgriggfihg8ivghjrg9jogrjxgvk7gokqgwkwg7lngm"
    s = s & vbLf
    s = s & "Dadra and Nagar Haveli|5vj95ojc5kj25riz5qj75vj9"
    s = s & vbLf
    s = s & "Karnataka|azlib2lzatmdb5mgasmvavnlannuazo0avogaeokabp0aiphaepna2pja1q5a9qba8qlawqjaqqrasr1a7qpabr7air7air0axrabgqybfr4bkr1blrcbyrfbxrpc6rvc2sbbxs9bssgbcsbb2skawt3b7t6b4tgautoactma5tv9vtv99tg8ytg8gt18bsn7usg7ysb7ssc7prc7cqb6ypw74pt6yps74pp77pb74ov6yot78op7eo974nq7mnn7zn787nb8qn68qmk93mq9lmp9jme9sm69zm9a8lpanlcazli"
    s = s & vbLf
    s = s & "Maharashtra|enhpeci4eiiaefinelirekizecj3eijcebjnewk3eokbeik5ebkce6l0drkvdtk4dmjwcojxcgjpbwjjbvk1bpkbbdk9b8klbekub0l9azlianlca8lp9zm99sm69jme9lmp93mq8qmk8qn687nb7zn77mnn74nq7eo478op6uow6noo6foq61nr5xmf5llm5rlk5klg5kl95plb5ikx5okz5kks5qkm5nkg5ekp5fk95qkd5ek65jjz5cjz59jl5cjb5ujd64j666ii6hip6qig6pi66bhw6hhx77hg6nhi6mh37bgv7khb8dho9aho9ahy9ii29whwa4heaqh6azhaaxhnbehnbxhdc0hicghjczh9dchhe2hcebhnenhp"
    s = s & vbLf
    s = s & "Andaman and Nicobar|u0zeu0zztsziu0ze,sjuxshv9sav9sauxshussjux,t1rgt2s1svs9t0srsusvsou1shtlsnt4sst6spset1rg"
    s = s & vbLf
    s = s & "Assam|vkalulbauib7u4c1ttbztfcgtkcqt2dvsudxsqdssee8s4e2s3dasedbsbd5stcusjcjsncdsac6s2cas6bsrmbsrgbzrdbuqyc8qnbypobxpaclpbbxp4bnpbbhpcazpwasr1axr6asrpawsoaktlaptzaiuh9tus9ww79ewh9ew99qwja6vzaavkal"
    s = s & vbLf
    s = s & "Manipur|uycluucwv0d4ucekt0e9t5detjcrtqcwtxchukciuucauycl"
    s = s & vbLf
    s = s & "Nagaland|vnb3vebavjbtv3ciuucjuucaukcitxchtqcwtjcrtfcgttbzu4c1uib7ulbavkalvnb3"
    s = s & vbLf
    s = s & "Meghalaya|sbd5rwcxpycypbcspacmpobxqnbyqyc8rdburgbzrmbss5bss2casac6sncdsjcjstcusbd5"
    s = s & vbLf
    s = s & "Punjab|a25ra55v9z5xa863a86fa06d9s6s9f6p9g7197778j748a7f846z6p6w6t6n6o6f7m5j7f5f7k527h4m8c478d3y8l40903q923v8q428o4a914f9d579l53a25r"
    s = s & vbLf
    s = s & "Rajasthan|7g6y7j7p8g7t8q8m99969498969l9f9l9d9c9k9b9j959u9fa693a89sao9mb4aeaxajb6anataxb6aqbsaqblb1agbm9qc89tcka3cqarcmascya6d4a3dcafdoa4doa6e69edy95eg8pem8lee8ye98ydh89dh88da8hd98ad98ed280db7sd87zdf7vdk7qdf7odr7udu7pe27zec7yes7gfa7off78fl6sf76ef363en64eb5yed5re55xdx5sdr5kdy55dr51du4wdl4kdi3edj2xcn2xc92hc92abz2db81jav1oae2k9d2s9d359r4d9f4x8f5l83646y6s6m6p6w7g6y"
    s = s & vbLf
    s = s & "Uttar Pradesh|dx8df78xfd98g09kg79ign9sgz9rh2a0hoa8hta1ica7izb2imb3ifbaiqbeiiblilbrj8c7iuccioc8hrcwhydqhtdshvdyhleghaehh1ebh5dnh0dhgjdlgfdcg4dbfncwfacxf4d9eqd5etcve7d4eccwe2cmdocyd3d1d7crd1cud1cod0cxcpcxcpcscjcxckchc4csccdkcndvcfe4c3dvbwdzbpdbbxcwbtcncecccqbcclb0bravbpapataxb6amaxajb4aeap9vao9may9gaz93al8dag7bb46ebg6lb76xbb7bbp7abr6ycl7mcc7rcl80cq7yd78bdm8adt8hdx8d"
    s = s & vbLf
    s = s & "Uttaranchal|dx8ddt8hdm8ad78bcq7ycl80cc7rcl7mbr6ybp7abb7bb76xbg6lb06dba68b65wbe5gbv59cn5hcj59cr53d55ldo5pe45ze266ez6kea76dx8d"
    s = s & vbLf
    s = s & "Jharkhand|mxcvn2dmmwdnmse6maecm7emlveilseql5f3kwewknf2kqfflgfnlbfxlpg7lugjlngmkwg7kqgwk7gojxgvjogrjrg9ivghihg8iwfoijfgiieui9ewhyeahqe7htdrijdlj3e0jgdrjsdykfdpkndfkwdglddzljdpm2dnmdcwmmcqmxcv"
    s = s & vbLf
    s = s & "West Bengal|o1agogavpcazpeb8ozbyoibqoabcodblnybknnb4nkbbnrbgndbpnac0occso9cxnpcwnkdanbd8n7dlnqe0o1e1nteuo3f1o0fbobfeo6fooggpofgzo8gxoghco6h6o0hfo2gqnxgynygnnuhgnrgynphdnkh8njhdnhh5nhhgnfgon2gdndgsn1h7mkhdm8gym2h0m0gtlognlugilpg7lbfxlgfnkqffknf2kwewl5f3lseqlveim7emmaecmkedmse5mwdnn2dmmwcnn9cjmxc0njbgnab7ndaxn6adnlajo1ag"
    s = s & vbLf
    s = s & "Bihar|nab7njbgmxc0n9cjmxclmxcvmmcqmdcwm2dnljdplddykwdgkkdfkadrjsdyjgdrj3e0ijdlhydqhydghrdbhscuioc8iuccj8c5iibmiqbeifb7izb2ilaqica3im9zj7a8j9alk0aykeatknb6l7b4lobdm2b6mdbgn1bbn7bfnab7"
    s = s & vbLf
    s = s & "Sikkim|o1agnlajn7abnb9gnv99o59eo29zo8a8o1ag"
    s = s & vbLf
    s = s & "Chhattisgarh|ihg8iggfhzgrhshphjhzgyhygpicgliagojbgzjeh0jlgjjmgajbg0jcgdk5ggkrfnlkfhm5f1m6ezlpeplpenlde5kzebkceik5eokbewk3ebjneijcecj3ekizelirefineiiaeci4f6gdfrg7gdfggef9g3f1fqf0fqekgteoh4eehheihwe9i9ewiieuinfniwfoihg8"
    s = s & vbLf
    s = s & "Madhya Pradesh|h4eegteofqekfqf0g3f1gef9gdfgfrg7f7gbelhqe2hcdchhczh9cghjc0hibxhdbehnaxhnazhaaqh6a4he9whw9ei19aho89hn7gh97bgv6zgy6xgh74ge6wg97ag37dfv78fl7off7gfa7yes7zec7pe27udu7odr7qdf7vdk7zdf7sd880db8ed28ad98hd988da89dh8ydh8ye98lee8pem95eg9edya6e6a4doafdoa3dca6d4ascyarcma3cq9tck9qc8buatclb0crbgceccbtcnbxcwbpdbbxe0c3dvcge4cndvccdkc4csckchcjcxcpcscpcxd0cxd1cod1cud7crd3d1docye2cmeccwe7d4etcveqd5f4d9facxfncwg4dbgfdcgjdlh3dkgye6h4ee"
    s = s & vbLf
    s = s & "Puducherry|dotgdjtmdgtfdotg"
    s = s & vbLf
    s = s & "Tamil Nadu|e5rke9rre1stdotgdgtfdmtmdnu6dhuadnu8douodiuqdouwdovkd0vlclwkd7wycowtbzx1bqxbbkxyb0ybapy9ahy2aoxrajx5atwlakwfaovnakvhabvma6vja7ux9zupa0ud9pue9tu89gtw9qtra5tva9tnattob4tgb7t6awt2bascc0smcds3cvs3d8rqdlrvdwrhe5rk"
    s = s & vbLf
    s = s & "Gujarat|78fl7dfv7ag36vga74ge6xgh6zgy6mh36khd6nhi77hh6bhw6pi66qig6hip63il64j65qj85riz5kj25mj85cjb5mig5ghz58i05dhw56ho5uh755hb5dgw53gx57gn5lgk52gl4zgf4ogj4vgm4vgs4ih54vhd4mhw3iif31ih28hy0ygj13ga19gk2dg72sfj2nfp2bfn1pfy0ufm0cf30bev0sej08ew00ev06et01ep05eh0oef0pdz25e62sdv32e33gdv3ado3edj4kdi4wdl52du55dr5kdy5sdr5xdx5re55yed64eb63en6ef36sf778fl"
    s = s & vbLf
    s = s & "Goa|6you74ov77pb74pp6yps6lp56tp66kp06not6hor6noo6you"
    s = s & vbLf
    s = s & "Arunachal Pradesh|vnb3vkalwja6w99qwh9eus9wuh9ttzaitkapsoakryaqrua3rka4rd9tsl9hsn98ta8puh88uj7yuw7qvo82w87pwo7owy7twr83wx80x78dx18mx38vxc8nxk8yy294y29ixj9wxuahxca6wpabvnb3"
    s = s & vbLf
    s = s & "Mizoram|t1dwt0e9tdectiestgfgt6flt6gnt2gnszgwsngpsjgxs5evs7e3see8sqdst1dw"
    s = s & vbLf
    s = s & "Tripura|s7e3s6eqrreqrmfjrdfpr5fbr3fkqueuqzefrfe4rpe7s1dps7e3"
    s = s & vbLf
    s = s & "Daman and Diu|5gix5iit5gix"
    s = s & vbLf
    MapData_in = Left$(s, Len(s) - 1)
End Function

Private Function MapData_mx() As String
    Dim s As String
    s = s & "1295|811"
    s = s & vbLf
    s = s & "-99|wlclwmcuwlcl"
    s = s & vbLf
    s = s & "Baja California|5j3y5o485x495z4m5f435j3y,3x10431b3y1z462849384j3n5d495i4r5o4o5z586a5b6d5u4w5u4r513v45313o2x302n2s2n2d2b262b1v1u1720131q0v1f0845003s0j3x10"
    s = s & vbLf
    s = s & "Baja California Sur|729l76a56w9u7398729l,4q5u6d5u6g667b6z78747h7m7m7m7g787v7p818m8r9t8oa48tai94ao99ae9jar9paq9vb8a4bda1bx9ic694bc7ma37ga6789q7a9w759v729m778z708c627m5z7c5v7e5y745t7e5f7g54744h6w4e6l3u673r614e644m604u6c52674w634u674q5u"
    s = s & vbLf
    s = s & "Coahuila|l365kw6ako64ki68kd6njy6uk072k871k67gjh7vk88wk38ykn98jz9fjxa4jh9sj19vj29qie9dhv9fhn9wh79pgw97h57ygr7jgd5yh44lhb4mhm4bht3pi83ija3nk44hkk5il365"
    s = s & vbLf
    s = s & "Chihuahua|h44lgd5ygr7jg57dfp7wf27net7re17adu7sdk7wdf8ld08sci87c183br77b470b16gah5mb65gaz44b63cb42qal2dao1qbj1qbj16dm17dt1jf92mfq3sh44l"
    s = s & vbLf
    s = s & "Durango|gr7jh57ygw98h79phn9whu9hi19qi1a8h5a7giaqgjb8g7bifzcwfycpfqcrfhcgf7cmf8c5erc0efbpe6b6e7aqduabddaccv9ocs98cz8sdg8ldk7wdu7se17aet7rf27nfp7wg57dgr7j"
    s = s & vbLf
    s = s & "Sinaloa|d08scs98cv9odgafduabe7aqe8bcefbperbvejcceocoefcqcvauc0a7ccaecba6bsa0bt9mbo9sbf9fbl9lbs9jax93ax8wak8zau8kal8uad8qah8va68rab8pa58lab81aj82ai7wb77cbd70br77c183ci87d08s"
    s = s & vbLf
    s = s & "Sonora|6x4c6w4x6l4r6p4e6x4c,ao1qal2db42qb63caz44b65gah5lb16gb06ub974b77cad7xa57g9s7g9k6y8x6q916q8t6a8x60895x724n6z486s46602j601v5e1q5d1i501b4s1i42143s0j41098b1qao1q"
    s = s & vbLf
    s = s & "Zacatecas|jxa4jhati9bqifcbitcpjcckjdd6j5dhi9cphuczhmdhhvdxhpe6hfe6heehgme9gmdvgvdsgvdihadbhfcxh1cngwd4gqd5gscngncjgid2glcdgcccgecufycyg7bigjb8giaph5a7i1a8hw9fiq9gj29qj19vjh9sjxa4"
    s = s & vbLf
    s = s & "Nuevo León|l365l769kz6gl56jl676ld7al97hlj7klj7ult7zlv89mi8cmi8ymn91lu9ilt9ulo9sl6a3lba6lbapliayl2b4kzblkqbmktbrkhbtk6afjxa4k19mjx9ik49bkn98k38yk88wjh7vk67gk871k072jy6ukd6nki68ko64kw6al365"
    s = s & vbLf
    s = s & "San Luis Potosí|ktbrkzc2kvcblecjlecellcglrcqmecqmqczmndbmhdbmmdjmfdomhe9lve6lsdqlde1kfdpk6dxjsdlj5dhjdd6jecpj5cjiucqihcci9briebkijbljhatjxa4k6afkdbrktbr"
    s = s & vbLf
    s = s & "Tamaulipas|necymxcpm7culscrllcgleceldciktc7kzc2kqbmkzbll2b4liaxl6a3lo9slt9ulu9imn91mi8ymi8clv89lt7zlj7ulj7kl97hld7al676l56jkz6fl769lf6dlh70lw7tmx89nj8ans8io48dncb2ngc3n9cjnecy"
    s = s & vbLf
    s = s & "Aguascalientes|isd9ibdphmdhhvcxi9cpisd9"
    s = s & vbLf
    s = s & "Colima|gxh2gmhefngsg9gcgigigqgegxh2"
    s = s & vbLf
    s = s & "Jalisco|hqdlicdpisd9j5dhj3e3iiesinf1ihfahdfnhsfyhog1hrgfhzgihvgqhah2h5gygxh2gqgegigig9gcfngtf7gleef9euf4f1eoffeig0ewg2ebgee2g3dwg8dkfvd6fycygecugcccglcdgid2gncjgscngqd5gwd4h1cnhfcxhadbgvdigvdsgmdvgme9heehhfe6hudzhqdl"
    s = s & vbLf
    s = s & "Michoacán|kkfikqfukpghjzh9k5hujyhmithiieich2hxgohigrh5h5gyhah2hzgjhrgfhqfuhffthefmimf9iqfjj7fcjafqjpfnjqfuk9fwkkfi"
    s = s & vbLf
    s = s & "Nayarit|fzcwfwd7g8dkg3dwgee2g2ebg0ewfgeievexeleuexegezdzegdbedcoepcnejcceoc0f8c4f7cmfhcgfqcrfycpfzcw"
    s = s & vbLf
    s = s & "Campeche|wwg7xcgqx6ihv4iiv4iauji4u4ibtsi2tshotkhotfhhu0heu4hitwhku2hju6hsu6hnujhpuwhfumh8uuh2ujh8veglvfg4vpfsvtervtf4w7f7wwg7"
    s = s & vbLf
    s = s & "Oaxaca|rujbrjk3rlkjr7kfrkknqvkhr1kbqskeqpk7qhkeqtkhqdkiq2krosl5mikcmsk6n5jhmsj3mridmzi8ndibndi2nlhtnrianzi1oai3oohmoohfp8i2pli3piiipoiuqbilq9irqmj8rujb"
    s = s & vbLf
    s = s & "Puebla|olhqoai3nzi1nrianki1nlhtnhhvnbidn8i7mridmhiblzhym5hnmdhqmfgfmxgvnkgmmvfyn1fnmufhn6f4naernnf4nef8nifjnmfmntfgo4fmntggobgonzgtnwhdo6hnoihkolhq"
    s = s & vbLf
    s = s & "Tabasco|v4iiv4j6umj6u6ifu0idt3j1suitsuicsii9s5j1s4isrlierjhzs7hqsnhpsohut5hit7hqt6hhtfhgtkhotshotsi1u3iaudibuki4v4iav4ii"
    s = s & vbLf
    s = s & "Tlaxcala|mfgfmcgan2g3nlglmxgvmfgf"
    s = s & vbLf
    s = s & "Distrito Federal|m2gwlmgplvgbm2gw"
    s = s & vbLf
    s = s & "Guanajuato|l4e0l7e8kuebkrenkaeokbf8kkfikfftjsfvjpfnj9fpj7fciqfjihfainf1iiesj3e3j5dhjsdlk6dxkfdpl4e0"
    s = s & vbLf
    s = s & "Guerrero|lghflnhpluhkm9i7mriemsj3n5jhmsk6mikcm9k1l9jvjoj6itieieicifi1iohzithijyhmk3huk1h6kdh7kjhrl9hblghf"
    s = s & vbLf
    s = s & "Hidalgo|n5f6mufhn1fnmvfymzg6mrgamegamfg1m2g0m0fqlkg2lefkl2fel3f5lgeylkefm0e6mhe9mke1moebmte8n0egmweqmoepmif6mmfcn2ewn5f6"
    s = s & vbLf
    s = s & "México|megamegzm2gwlvgblghfl9hbkjhrkdh7k6h6kpghkqful2felefklkg2m0fqm2g0mfg1mega"
    s = s & vbLf
    s = s & "Morelos|m2gwmegzmdhqm6hnlyhtluhklnhplfhglogum2gw"
    s = s & vbLf
    s = s & "Querétaro|lye7lkeflgeyl3f5l0fjkoftk8ewkcelkpeokuebl7e8l5dwlhe1lsdqlye7"
    s = s & vbLf
    s = s & "Veracruz|necynldinxdunte7nvdvned6o2euowfxp3glpph9pgh7pkhcqchdqshmr2i1rjhzrlies4its3j4rujbqmj8q9irqbilpoiupjikpli3p8i2oohfolhqoihko6hno4hgnxhfnzgtobgontggo4flntfgnmfmneffnef8nnf5neern5f6n2ewmmfcmif5moepmweqn0egmle8mfdsmmdjmhdbmndbmrd0mgcrmxcpnecy"
    s = s & vbLf
    s = s & "Chiapas|umj6vejtvik4vsk7vqklu9kntqlntvlvtomjt3lrrlkjrnjqsii9suicsuitt3j1tkimu6ieumj6"
    s = s & vbLf
    s = s & "Quintana Roo|x7ibxcgqwwg7wyfzxmfsy7fgyaf7yvezz1dxzddzzhduz8dtzldszxebz5fjz3g1z3ftysg6yvgdz6gaywgjywgqz4gmyoi0yfhmygh6y6hnxwhoxiiex7ib"
    s = s & vbLf
    s = s & "Yucatán|z1dxyvezyaf7y7fgxmfswyfzwwg7w7f7vsf3vueiwce8yddrz1dx"
    s = s & vbLf
    MapData_mx = Left$(s, Len(s) - 1)
End Function

Private Function MapData_es() As String
    Dim s As String
    s = s & "1295|1061"
    s = s & vbLf
    s = s & "Álava|ht2fho2sib2wim37ie3nih3why42i643i64ghx4ahl4eha41h445gp3mg93igb34g13bfw35g12xgo2ygj2kg62mg825gn21gr2fh72mhk2nhi2ght2f"
    s = s & vbLf
    s = s & "Albacete|m2h4m5hhm0hklfh8kvhfkkhzklijk8irjxiijhitj5isibjqhtjji4izhyighridhqi3h9i0hkhch9gtgxgnh4g7h1fxhafbhwf8i9flieffihfmj4fhj0f6jafejvfgkkeylffdl8g8ljgmm0gmm2h4"
    s = s & vbLf
    s = s & "Alicante|mjkcm6k5ltjhlziwloielui4luhlm5hhm1h5mxhgn7hamyh3npgtoxgzp5hbn6inn7j4mwj9mjkc"
    s = s & vbLf
    s = s & "Almería|k7lxjrmjjinfixo5ibnshsnvhdobguo3gao4g9nygjnrgfnkgnnaglmygzmchimihklxiblgiikaipk4jbkaj9l0jplpk7lx"
    s = s & vbLf
    s = s & "Asturias|cm1cck1rc41sc022bl1wb12c9w2n9h2k972t8q2i832o7q2j7d2y6o33632n6i2b6f2566295m1e620t8i0s8y0p930g9j0taa0ta80zaj0vcm1c"
    s = s & vbLf
    s = s & "Ávila|c491c399ch9qcia5cpa5cvatdkamdhavd7avd4bkcwblcqbwckbtchc9bvc2bgckb9cgawcoahclaec39xcb9fbz9jbj9sbd9ybja4bda6b39zaza9axava9b39mb094bc90bp98c491"
    s = s & vbLf
    s = s & "Badajoz|b8hcawhd9uid9xj99gji9gj794j88tjs88k17ljm77jq72jj6kjf6lj868j35sj854ia5chb5xgw64gc62g45ng15dfm5rf35yfb5xew6lf46ofr78fv7ufr7vg08bga8nfy8pg697fw9ig49pg29ufoaaftaffaavfcb3f1bnf5c5evbzfbc8ftbufqbog1bsg8bgg8brgrb8hc"
    s = s & vbLf
    s = s & "Baleares|sch9sphlsehhs6hmsch9,spg1stgas8gzrrgsrrgkrzgis4g4spg1,wxd3wpdax0dcwtdpx1duxedqxpdyx4f2wnfgwbf5vwf4vmehv6esv0ekutelurebvodlwxd3,zecszsd1zzdfzwddzwdlz1d7ynd7ymctzecs"
    s = s & vbLf
    s = s & "Barcelona|vv7cul7ztz8mst8ws57isc7ds96vsm6ysu6qsv69t267sx64t45ksz59tl52tx55tz5ouk5nv25xv16guo6juo6qv973vs71vv7c"
    s = s & vbLf
    s = s & "Burgos|hu3ygz3kh33fho3hhu3y,h13ygf3zgb49gh4mga5ggj5ugt5wgo6dg66ufw6lfw6xfe7jew7mel7zdw7edq6le967dx6ae15zdr60dn5pdf5od94td44rd54ldc4ld83sdz3be23jeg3eef35e734ed2xe02zef2few24fi28fy21g824g62mgi2jgo2xge31g12xfw35g13bgb34g93igj3ih13y"
    s = s & vbLf
    s = s & "Cáceres|9fbz9xcbafc4abdeakdgaidtawdpateebhf2b6f5b3f1avfcaffaaaft9ufo9pg29ig497fw8pg68nfy8bga7vg07ufr78fv6ofr6pfd6jf25xew5yfb5rf35ifh58fa58eu4le260e16dcy5zcj60c76ec16jc575c17cbs84bc8qby8xc097bt99bz9fbz"
    s = s & vbLf
    s = s & "Cádiz|ayn8b2npatntajnpagod9qova7owahpjalpiagq6a7q1a6qg9qqn8xq18lq07vou83p188ow7yok7poi7ko77tnn8zns94nj9knd9wnha3n3a6neain6apneayn8"
    s = s & vbLf
    s = s & "Cantabria|g81hg71ofh1wfi28ew24e32qe130ed2we837ef35eg3be43jdz3bdu3idk3fdm38de39dc2wcw2lc22obr29c31tck1rcm1cdh1cec11el13eg1af50yfh15fa19fe1bg81h"
    s = s & vbLf
    s = s & "Castellón|ozahpxb6pgc0o1dynmdoncdxn4domvdumsdjmldlmbd5mjcumxcqn3c5ngc4nsbpnnbgntbcnrawnjaqnxalo1abomalozah"
    s = s & vbLf
    s = s & "Ceuta|afr6aaqxalqyafr6"
    s = s & vbLf
    s = s & "Ciudad Real|bhf2boeibzeobyf0bhf2,gtesgxf7h6f1hcfhh1fxh4g7gxgnh9gthkhch9i0gyi8gmicggi6fri6feiff5iaf1igekide9iidbigd7imb8hcbrgrbgg8bsg8bog1bufqc8ftbzfbc5evcceuckejcqeqdcerdkefdvefdlf6e2f7e2fdeefif5fdfuesgtes"
    s = s & vbLf
    s = s & "Córdoba|d9imdjjcd8jtd8kfdikudfl3dzlvdem1d4mlcymacemhc5m1btm0bckuaal3aikl9tjf9zj29tigawhdb8hcbohhbqhpcsihd9im"
    s = s & vbLf
    s = s & "Cuenca|jrbmk0bzkqcbkxcxlgcxlid2lcd6l6e1kwe2klehkkeyjvfgjafej0f6j4fhihfmieffi9flhwf8hafbh6f1gxf7gve7gadegdd1g6ctgfcogecfglcggmc9gucgh3c9h4blhlbfhxbjhtb5i8b6i6awieb0ijarjfaxjrbm"
    s = s & vbLf
    s = s & "Gerona|vv7cvs71v973uq6suo6kuz6jv45zuk5ntz5otx55te53t24gtm4ntu4yuj4ov651vk4zvm4rwa4jwx4owy4yxa51x55bwu59wr5ex05wwz6ivv7c"
    s = s & vbLf
    s = s & "Granada|idjqipk4iikaiblghklxhimigzmcglmygnnagfnkgjnrg9nygao4fro4fjoaeoo6efnqdlnfd9n4d4mldem1dslveelxejlnfbl4fklbg1l2gnl6h6k4hojshojlidjq"
    s = s & vbLf
    s = s & "Guadalajara|j491je90k99qkha8kfazk4azjrbmjfaxivaqiiasieb0i7awi8b6htb5hxbjhlbfh4blh3c9gucggmc9gfcggcc2g4c4g9bmg2b8fub5fsarfealfba9fj9if690fj8ufi8ngw8gh18nhp8thp92i59ciw95j39aj491"
    s = s & vbLf
    s = s & "Gipuzkoa|jx1pji1zj52qil32ho2si61lix1qjh1mjr1djx1p"
    s = s & vbLf
    s = s & "Huelva|88k18dkh86ki84kq7vkm7ikq7al37nl67vlr7pm37rnw7dnd6cmo6gm865mf69mn5smh4zmk4pl65cjw5qjo60jq68j36lj86kjf72jj77jq7ljm88k1"
    s = s & vbLf
    s = s & "Huesca|qa3rqk42qe4hqi58q965q16cq36lpe78pp7ppf86p683ot8doc8ao17jnu7ln971mt6bm963mb5vmk5uml54mh4tmf56m359mc4um54nm33xmb38mk30n13ino39o43fof3soz3np93uph3oqa3r"
    s = s & vbLf
    s = s & "Jaén|htjjh6k4gnl6g1l2fklbfal5ejlneelxe4lydfl3dikud8kfd8jtdjjcd9ihf0igf5iafeiffri6ggi6gmich9i0hoi2i4iwhtjj"
    s = s & vbLf
    s = s & "La Coruña|480840163q1c3l1q3l323a3a2k392i3g1j3q1c3y173t0r4b0m40123b0k3k0f30092w0233012j0i2807270y1x0t1r171k1l1q2e1e2h1j2k1c2v1n2y1a2m162z112j142l0s3a0i390a3o033t093o0f49004808"
    s = s & vbLf
    s = s & "La Rioja|i64gj24mk25ek35njq5nji5wjn6ajc6fj06bix5tik5uih5ohx5rhp65ha62hc5qgy63ge5oga5ggh4ugb4agf3zh13yh345hb41hl4ehx4ai64g"
    s = s & vbLf
    s = s & "Las Palmas|00zz00zz00zz00zz00zz00zz00zz00zz00zz"
    s = s & vbLf
    s = s & "León|bs22c22obl38bk4ubf4vbg54b858b153an5eac5eac609p5v9j5n8t5p855m7v5f6u5e6m5a6r4z6h4q6j4h5v4f5z3q6f3d6i307d2y7q2j832o8q2i992t9h2k9w2nb12cbl1wbs22"
    s = s & vbLf
    s = s & "Lérida|t24gte53sz59t45ksx64t267sv69su6psm6ys96vs77lrp7mrm7wrc7xr28cpw8kpq8fph8rpe88pp7ppe78q36lq16cq965qi58qe4hqk42q73lq93are3irk3qs33qsc4nt24g"
    s = s & vbLf
    s = s & "Lugo|5x125m1e65286f246i29632n6e2r6i306f3d5z3q5w4c5j515c4q4z4m4f4r3p4e3l463r3p3f383o2u3j223q1c40164808530e5d0t5y0t5x12"
    s = s & vbLf
    s = s & "Madrid|gfcggdcqfactehdcebd8eycuezcldic0d7c8d0bxcmcachc9ckbtcpbwcwbld4bkd8audiaudqace0aae89pf690fj9ifba9fealfsarfub5g2b8g9bmg4c4gcc2gfcg"
    s = s & vbLf
    s = s & "Málaga|d4mldan5efnqeko5cvo7c8oxbloxavp8aopna7ow9roxagodajnpatntb2npayn8bkmubhmmbvmpc3mcckmictmad4ml"
    s = s & vbLf
    s = s & "Melilla|gut4grsygut4"
    s = s & vbLf
    s = s & "Murcia|luhllui4loielziwltjjm6k5mjkcmakrmol4m3lclol9lmlfl1lbk7lxjplpj9l0jbkaink2iejlj5isjhitjxiik8irklijkkhzkvhflfh8luhl"
    s = s & vbLf
    s = s & "Navarra|mk30me32m93il54bks5fl25yks6gjj62jq5nk35nk25ej24mi64gi643hy44i53wih3win2yj52qji1zjx1pk61pka1vkf1rkr1tkt25km2gkr2lkx2ml32cl62kmk30"
    s = s & vbLf
    s = s & "Orense|5v4f6j4h6h4q6r4z6k5e605v63695n675h6k4w6t4s6m4g6q4g6k456h3p6m3o6f3a6r2y6s2t6g36602v5w2z5a2p592i4g2y463d4a3l463p4e4f4r4z4m5c4q5j515v4f"
    s = s & vbLf
    s = s & "Palencia|dr3jd83sdc4ld54ld44rd94tdf5odn5pdr60e260dx6ae967dq6ldv6xdn6tct6yco6pcg6rc86hbw6rbo6dbd6fbj5mb95mba5cbm4dbn3qbi3mbw2rcu2kdc2wde38dl37dh3ddr3j"
    s = s & vbLf
    s = s & "Pontevedra|3f383r3p3l463d4a2y462i4g2p592z5a2x5j1r5z136i125q1s4y1459184z1p4m174r0y4i184k1j3q293l2k393f38"
    s = s & vbLf
    s = s & "Salamanca|ak8yb094b19uabav9zaza6b39ybj9sbd9jbj9fbz99bz97bt8xc08qby84bc7cbs75c16jc56ec16lbr6fbh6ja1679i6l9c6z8n7u8l8u928z8r9l8qah95ak8y"
    s = s & vbLf
    s = s & "Santa Cruz de Tenerife|00zz00zz00zz00zz00zz00zz00zz00zz00zz"
    s = s & vbLf
    s = s & "Segovia|f67lg38jfi8nfj8uez93e89pe0aadrabdkamd7alcvatcpa5cia5ch9qc399ce8gcq8kcm85dx7te17kep80eu7nf67l"
    s = s & vbLf
    s = s & "Sevilla|9tjdaiklaal3bckubtm0c5m1c9mdc3mcbxmobhmmbkmuarneajn6a6nea4n39wnh9knd94nj8zns8fnq83nk86nh7tnk7pm37vlq7nl67bkz7ikq84kq86ki8dkh88k18tjs94j89gj79fji9tjd"
    s = s & vbLf
    s = s & "Soria|jn6ajt76ja7jje85j688iz81it8fiv8xj491j39aiw95i59chc8mh18ngw8gg38jfp88fq80f77nf77hfe7jfv6xfv6ng66uh95qhd5sha62hp65hx5rih5oik5uix5tj06bjc6fjn6a"
    s = s & vbLf
    s = s & "Tarragona|st8wr59fqfa7quakqbb1q3azqhatq4awpxb6ozahp9a6pb9mp395pq8fpw8kr28crc7xrm7wrp7msb7ls87usg7xst8w"
    s = s & vbLf
    s = s & "Teruel|p39bpb9mp8a7onalo1abnxalnkapnjavnrawntbcnnbgnsbpngc4n3c5mxcqmcd2mgdembdhm3d4lid2lgcxlpcsl4cakzchkpchkqcbk0bzjrbmk4azkgaykha8k99qko9qkv9bl79cl893lo90m19am794mf98mk90mp96mx8wmv8gn68sn18en88cng8mog93ol9dp39b"
    s = s & vbLf
    s = s & "Toledo|g6crgdd1gadegve7gtesfuesf5fdeefie2fde2f7dlf6dvefdkefdcercqeqckejcceubzezbzeobpeibhf2ateeawdpaidtakdgabdcaecmaxcobacgbfckbvc2clcad0bxd7c8dic0ezcleycuebd8efdcfactg6cr"
    s = s & vbLf
    s = s & "Valencia|mgdemldlmsdjmvdun4doncdxnmdoo1dynoennof2nzg4oggsnpgtmyh3n7hamxhgm4h6lzgllhgkl7g5lffdkqf5kjevkse6l7e1ldd5lwd1m5d6m6dhmgde,lgcxkxcxkpchkzchl4calpcslgcx"
    s = s & vbLf
    s = s & "Valladolid|a861a669a2679y5ta861,bc55b95mbj5mbj5tbd6fbo6dbw6rc86hcg6rco6pct6ydn6tdv6xe17kdx7tcm85cq8kce8gc98vbp98be91b094af8wak8pag7zaq7rab6yal6sal67ac60ab5hb153bc55"
    s = s & vbLf
    s = s & "Bizkaia|i61lhx2dhi2ghk2ngw2kgn21gc28fw21fi28fg23fh1wg71og81hgl1mgj1fgt18h916hf1ghi1bi61l"
    s = s & vbLf
    s = s & "Zamora|9y5ta267a669ac60al67al6sab6yaq7rag7zai959k8q8y8r8w918p928j8u7f8j857m7v7c797b7b6l756a6s6d6j67676c5z5w6m5a7e5i7v5f865m9j5n9v5x9y5t"
    s = s & vbLf
    s = s & "Zaragoza|pf86ph8rp395p39bol9dog93n38cn68rmv8gmx8wmp96mk90mf98m794m19alo90la93l79ckv9bko9qkf9rje90iw8yis8kiy82j688je85ja7jjt75jn65kt6fl25yks5fl54bm53lm54nmc4um359mf56mh4tml53mk5uma5wma65mr6an56on971nu7lo17joc8aot8dp683pf86"
    s = s & vbLf
    MapData_es = Left$(s, Len(s) - 1)
End Function

Private Function MapData_it() As String
    Dim s As String
    s = s & "1000|1295"
    s = s & vbLf
    s = s & "Modena|av6nat6rb46yak75ag7kak7ta887ac8la58na58w9x8v9u989k939997918w9p7xa06qav6n"
    s = s & vbLf
    s = s & "Reggio Emilia|a06q9p7x918w888i8u7v916s9j6ia06q"
    s = s & vbLf
    s = s & "Parma|936q8u7v888i7m83778h6z896m8a6q7v7y6v836d8v6i936q"
    s = s & vbLf
    s = s & "Piacenza|836d7y6v7d7g747h6q7v627o627g6c7e6f6x6b6q6l6672627j697p61836d"
    s = s & vbLf
    s = s & "Bologna|ay73av7eb476bt7mc37lbz80c68cbh92b68uaq93au99ac9aa995a29d9t92ac8la887ak7tag7kak75ay73"
    s = s & vbLf
    s = s & "Ferrara|di74d770d87md27tcp7vcl7pc37vc37lbt7mbc79b476av7eav75b46yat6ray6lbp6tc46jcj6id96odi74"
    s = s & vbLf
    s = s & "Ravenna|dh8vd38xco8kcb91c18ybr97bh92c68cbz80c37vcl7pco7vd07ud87mdh8v"
    s = s & vbLf
    s = s & "Forlì-Cesena|dh8vdn9adg9ddc9pcz9tctabbw9xbs9jc18zcb91co8kd38xdh8v"
    s = s & vbLf
    s = s & "Rimini|ec9oea9ye2a2dn9nd9aactabcy9tdc9pdn92ec9o"
    s = s & vbLf
    s = s & "Genova|627o6q7v6m8a6w8p6s8x648h638m57894n8b4t864l7z4p7r4y7s52815d7t5e7g5w7r627o"
    s = s & vbLf
    s = s & "Savona|3v7y43834l7z4t8646903v963k9r399l38953g903f8m3v7y"
    s = s & vbLf
    s = s & "Imperia|3997399l3j9t2na723a821a02n963997"
    s = s & vbLf
    s = s & "La Spezia|778h7l9082997z9f7k987j9g6s8x6x8s6p8b6z89778h"
    s = s & vbLf
    s = s & "Carbonia-Iglesias|43oq4eov4ap743oq,4wnx58ot4toy4op845og49o545nx4fnl4wnx"
    s = s & vbLf
    s = s & "Medio Campidano|5lmq5rms5jnt4wnx4inl47np4bmq4zn45gmn5lmq"
    s = s & vbLf
    s = s & "Oristrano|4pl04vlc5lld5pls5ilz5lm95yme50n44gmu4jmd4cm94amf46m945lv4elo46kp4gko4pl0"
    s = s & vbLf
    s = s & "Sassari|55j25ij15kj65cj95ljd5mjv60jy61ke69kh5nl157kp4rl14gko46kp3yk53mk53qiy3xjb4fjf55j2"
    s = s & vbLf
    s = s & "Olbia-Tempio|7cjy70jt61kb60jy5mjv5ljd5djb5ij155j264i268ia6lib6mil6oif6xii6siu75iv6rj473j47ajd74ji7cjy"
    s = s & vbLf
    s = s & "Nuoro|7cjy7jkd7dks72la6tlb6alv69m95ymi5ilz5pls5lld4vlc4pl157kp5nl168ki61kb6cka6ljy70jt7cjy"
    s = s & vbLf
    s = s & "Ogliastra|73ne6emy6hms68mg6alv6tlb72la7blq73ne"
    s = s & vbLf
    s = s & "Cagliari|73ne72o66tor6aoe5zoi5mo95soe5np359ph4xpa4rpi4ope4toy58ot4wnx5jns5rms5lmq62mj62ma69m96hms6emy73ne"
    s = s & vbLf
    s = s & "Grosseto|c0dbc3drbme1bneebbemasehamenagegaoedame1a4dh9mda9qd09kcv9rcn9nc8acc3agceb3cfb6csblcsbqdbc0db"
    s = s & vbLf
    s = s & "Livorno|8xd98wdl8pde86df88d98qda8wd28xd9,9lcc9rcp9kcv93cv95bx8maw92aq93bh9abs9kbq9ec59lcc"
    s = s & vbLf
    s = s & "Pisa|9la8a0aha1an9uas9wb4aabja2c69lcc9ec59kbq9abs93bh92aq8maw8ja58wa491ac9la8"
    s = s & vbLf
    s = s & "Massa-Carrara|888i8i8q899n778g7m83888i"
    s = s & vbLf
    s = s & "Lucca|918w9n9g9f9y9ma59cac8ja5899n8i8q918w"
    s = s & vbLf
    s = s & "Pistoia|9u98a39da995ad9aaba2a1a79pa79f9y9n9h9c979k939u98"
    s = s & vbLf
    s = s & "Prato|aq99ala0adaba6a5aba2ad9aaq99"
    s = s & vbLf
    s = s & "Firenze|bh92c096bs9jbx9ybmacboajbgavarb6abb0a5ba9xb89uasa1ak9ma5a5a5aeabau98aq93b68ubh92"
    s = s & vbLf
    s = s & "Arezzo|ctabd8aadfagd1anctb2cwb7cobdcxbrd3brcbc6b6azboajbmacbt9zctab"
    s = s & vbLf
    s = s & "Siena|chc5cgd1bqdbbocub6csb3cfagceacc3a2c6a9bwa6b3abb0aqb7b7azbvbuchc5"
    s = s & vbLf
    s = s & "Matera|nljrnmkhnxksniljmwlkmultmsl1mdl5m6kqm7k6m1k1m9jum7jimhjemvjsn3jmnljr"
    s = s & vbLf
    s = s & "Potenza|mdj6mhjem7jim9jum1k1mcl3msl1mrmamjm6m2malym1lllylbm8l3lqlfl6kmk4kqjykgjpkgj7kuj3kyiklliglziulvj1mdj6"
    s = s & vbLf
    s = s & "Cosenza|nelmnem3n2mln4myoanlnyo0nlnznpohn3oln0oxmnorm5oxlzo0llnclbm8ljlzlslzm2mamjm6mqmamwlknelm"
    s = s & vbLf
    s = s & "Crotene|nzpbnzp2nhosncohnpohnlnznyo0oanlomnuojotoqp0ohpenzpb"
    s = s & vbLf
    s = s & "Catanzaro|nzpbn9prn6qrmxqmmoq5mrpsmfpomfpcm5oxmnorn0oxn2omncohnhosnzp2nzpb"
    s = s & vbLf
    s = s & "Vibo Valentia|mwqhmqqkmtqtmmqum4qhlpqmljq6m8pymkpmmsptmoq5mwqh"
    s = s & vbLf
    s = s & "Reggio Calabria|mwqhn8qvmbrrm4scldsfl5sal2rilhr9lpqmm4qhmrqumrqimwqh"
    s = s & vbLf
    s = s & "Caserta|i5hiighoiahsibidi3ifihiwhaj3gni5gxhygxhkh6hfhihohjhci5hi"
    s = s & vbLf
    s = s & "Napoli|iojdigjmijjzi1k7idjqhxjehdjjhaj3ijiuitj6ilj7iojd"
    s = s & vbLf
    s = s & "Benevento|jxi1jki1jlijj0iuixipilivi9iqi3ifibicibhrjkhejthkjqhtjxi1"
    s = s & vbLf
    s = s & "Avellino|kwipkuj3kgj7k3jrirjfilj8itj7imj2iniqj0iujlijjki1k5i2k2iekwip"
    s = s & vbLf
    s = s & "Salerno|kejgkukhlfl7l3lukulrkjm0jdl8jlkrj5jyick2imjvigjoiljdjujmjzjskejg"
    s = s & vbLf
    s = s & "Campobasso|jxg0jtgijygpjfgzjkheimhqi5hiifh1i8gwiggpieghj1fjjxg0"
    s = s & vbLf
    s = s & "Isernia|ieghiggpi8gwifh1i5hihjhchihohbhnh4grhogihlgahwg2iegh"
    s = s & vbLf
    s = s & "Bari|p5j7ozjfp5jnoqjmojjso8jmntjunajmmvjsmdj6mpiemvian3ifn6i5odimp5j7"
    s = s & vbLf
    s = s & "Foggia|luhhlyi5kwipk2iek7i5jrhvjthkjfh9jfgzjygpjtgijxg0lzfymcg4mdgflogzluhh"
    s = s & vbLf
    s = s & "Barletta-Andria Trani|n6i5n3ifmviampiemdj6lvj1lziulliglyi5luhhn6i5"
    s = s & vbLf
    s = s & "Brindisi|qtkdq4ktpqkkpjkmp0jdp5j7qljzqtkd"
    s = s & vbLf
    s = s & "Lecce|q1l2q5krqtkdr4kkrslkrfmmqqm9qdl7q1l2"
    s = s & vbLf
    s = s & "Taranto|p2jopekhq4ktq1l2pfl1oqkqoskip0kgodkdnxksnnkjnljrp2jo"
    s = s & vbLf
    s = s & "Trapani|evs2f1scesshessof4srf4swept5eotie4tjdlstdqs4e8ruearlems2evs2"
    s = s & vbLf
    s = s & "Palermo|hos4hwsfhxt0hktdhetah7thgrt0gbtafytafrtmfqt9fhtdf1t4f4sreusqerskf0sfevs2f4rmforifurvg4rugks9has1hos4"
    s = s & vbLf
    s = s & "Messina|k6ssjxsijjsjj6sbiyskj3ssinssikskicsti8smhwsohos4igs2jdrmjsrsk5rdk9rkkwr9l3rdk6ss"
    s = s & vbLf
    s = s & "Enna|izsrixt4j4t3j7tgj3tpivtkihtnigtviqtzifuchhu8hktdhxt0hwsoi8smidstikskinssizsr"
    s = s & vbLf
    s = s & "Catania|k6ssjsu6j8u3j3u9jaudj2ulj9uoj7uwiav4icuvi2ucifuciqtzigtviitmivtkj2tqj7tgj4t3iwt3j4sqiysmj1sdjfsbjjsjjxsik6ss"
    s = s & vbLf
    s = s & "Siracusa|jsu6k6uhk0unkdv9jyvjjtwdjivxj8vtjfvpj8vij7vdjevhj4uxj9uoj2umjaudj3u9jcu1jsu6"
    s = s & vbLf
    s = s & "Ragusa|j3uvjevhj7vdj8vijfvpj8vtjjvyjjw9ievxi1vaj3uv"
    s = s & vbLf
    s = s & "Caltanissetta|hktdhgu8i2ucicuvi2vahcuyhaufgwtygftvghthgttdgmt6grt0h5thhetahktd"
    s = s & vbLf
    s = s & "Agrigento|gmt6gttdghthgftvgwtyhauehcuyh4v0fwubfbtseztreotiept5eyszfhtdfqt9frtmfytagmt6"
    s = s & vbLf
    s = s & "Pescara|hle5hueehferhifgh9fjgzfagsfbgweygpehgue9hle5"
    s = s & vbLf
    s = s & "Teramo|hle5gue9gpehg6effpdng6d9h1czhle5"
    s = s & vbLf
    s = s & "L'Aquila|gpehgweygsfbhgfihig4hsg6hlgchogih9grgggdg7gifrgbfrg2eyfmf5f9fhfefsf7faepfcdyfsdwg5eegpeh"
    s = s & vbLf
    s = s & "Chieti|j1fjiagii4g6hig4hferhueeiwf8j1fj"
    s = s & vbLf
    s = s & "Roma|ezfff0fpfmfyfcg9exgdfch2ezh3eqgoech3dzgudwh1edhle1hgd4gkcxg3c6fobzfac6fbcef2cofbdcfbdtevdzexe5fbeef7emfhezff"
    s = s & vbLf
    s = s & "Viterbo|doeldpf3dkf8dhf2dcfbcofbcef2c6fbbzfabsexbbemboedbme1c3drc0daccd5cjdfchdnd5dsd8e7doel"
    s = s & vbLf
    s = s & "Rieti|fpdnfsdzfddyf8e4faepfsf7fmfdf5f8emfheef7e1f8dzexdpesdoelduene1eceaedepdwfadsfddifpdn"
    s = s & vbLf
    s = s & "Frosinone|fmfyfrgbg7giglgfh6guhah9gxhkgyhugdhwg0hhfwhnfjhjfjh9exghfmfy"
    s = s & vbLf
    s = s & "Latina|fch2fmhmfwhnfyhggdhwgyhugxhygni5gbi3g9i8fohzf1i6dwgxe2gtech3eqgoezh3fch2"
    s = s & vbLf
    s = s & "Ancona|gfb7gcbdf4bcekc1ecbiedb9fcacg4aqgfb7"
    s = s & vbLf
    s = s & "Pesaro e Urbino|fcace6bcdbazdfard9aud1aodfahd9aade9zdp9se6a2ec9ofcac"
    s = s & vbLf
    s = s & "Macerata|gnbsgbbufzc7fzclfqckfgctfgd5f9d8f0cxeud1ejc8enbteybqf4bdgcbdgfb7gnbs"
    s = s & vbLf
    s = s & "Fermo|gwchfwcrftd1fhd0ffcvfqckfzclfyc8gebtgnbsgwch"
    s = s & vbLf
    s = s & "Ascoli Piceno|gwchh1czg6d9fvdmfddiflcxftd0fwcrgwch"
    s = s & vbLf
    s = s & "Perugia|edb9eqcseud1f1cxfidafadsexdwekdpe9dxdzdhdedodacycrcvcfd3cjcjcec9cobwd3brcobed2ardfardbazdsb3e0bcedb9"
    s = s & vbLf
    s = s & "Terni|epdweaede1ecduendmekd8e7d5dschdncjdfccd5crcvdacydedodzdhe9dxekdpepdw"
    s = s & vbLf
    s = s & "Turin|3b58355g385n3m5y3g663c62306732702d6z23771p75117d0x700c6r0065135t1b571451194w1g4z264n2z4m3b58"
    s = s & vbLf
    s = s & "Biella|3b582z4t32473k443x4f3x4s3k5a3b58"
    s = s & vbLf
    s = s & "Vercelli|4343454a3z4b4k5y3e5x355g3a583k5a3r523x4h3k4432472w3n3r3j4343"
    s = s & vbLf
    s = s & "Verbano-Cusio-Ossola|4y314n3x4c3s43433r3j363o2x3k3i2z3h2j42204a214a2n4y31"
    s = s & vbLf
    s = s & "Novara|4n3x57574w5j4l5c4d5g3z4b454a453v4n3x"
    s = s & vbLf
    s = s & "Alessandria|4k5y4t6e5b6b5q6y5y72617q5g7g5b7m5d7t52814y7s4q7r4l7z43833w7y437s427g4f74446w426c3t6b3s6f3j653m5y475u4k5y"
    s = s & vbLf
    s = s & "Asti|3k633n6d426c446w4f74427g437s3v7y3q7m3w7d3m7d3h783k723a72306r346d30673k63"
    s = s & vbLf
    s = s & "Cuneo|3u7x39982p942j9a2g911q970w8u0m8g0q880k7x0u7g1a79366x3k723h783m7d3w7d3q7m3u7x"
    s = s & vbLf
    s = s & "Aoste|2x3k324g2o4q264n14510w4w0u4h0g490h3x0z3m173r273f2x3k"
    s = s & vbLf
    s = s & "Bergamo|8b378j3b853l824b7m4l7o55794z76546x526n456t416q3c85338b37"
    s = s & vbLf
    s = s & "Sondrio|8z1o9e268p2h8b2v8b3785336t3c6k326m2p642n691u6m1u6m276u2g7q28832p8a2k852c88237z1z841i8f1f8m1o8z1o"
    s = s & vbLf
    s = s & "Brescia|952b9b2n903f953v9a409w3w9f4l9h5690588o5u7o5d7l4o7r4f824b853l8j3b8b378b2v8y2a952b"
    s = s & vbLf
    s = s & "Mantova|ar65ap6ab86ma06r9j6i956q906o996h8z6j96698w6c92628o5u90589k569k5ha85vaf66ar65"
    s = s & vbLf
    s = s & "Cremona|7o557w5j91618w6c96698z6j996h936q8v6i836d7x637q656y5d6o5a6s4w6x527654794z7o55"
    s = s & vbLf
    s = s & "Lodi|6p526o5a6y5d7o6776686b5p6p52"
    s = s & vbLf
    s = s & "Pavia|6e5i6b5p6u5y6v666l666h6c6b6q6f6x6c7e657h5b6b4r6c4f5k4k5c4w5j57575k5n5m5g6e5i"
    s = s & vbLf
    s = s & "Milano|6s4w6g5c6h5j5m5g5k5n4w4r5u4j6c4t6r4h6s4w"
    s = s & vbLf
    s = s & "Varese|5d3w5e4e5q4f5q4n5f4k4w4r4l404y315736523f5a3j5d3w"
    s = s & vbLf
    s = s & "Como|6l2v6a30673j6d3t614f5f4g5d3y5q3q5j3h5r30662n6m2p6l2v"
    s = s & vbLf
    s = s & "Lecco|6l2v6u3j6l4g6c4f66426d3t673j6a306l2v"
    s = s & vbLf
    s = s & "Monza e Brianza|6q4e6o4m6c4t5q4j5r4c614f66466c4f6q4e"
    s = s & vbLf
    s = s & "Udine|g03cfw48f743f54gep3keu2cdu29dt20e51ye51rec1qec1egk1rgi1zfr2hfv2qgf2vg03c"
    s = s & vbLf
    s = s & "Pordenone|ev3vef3te53zdm3idk38dr2xdd2jdr24e32beu2cep3kev3v"
    s = s & vbLf
    s = s & "Gorizia|ga3zg746fs4dfx4ag03cgd3hga3z"
    s = s & vbLf
    s = s & "Trieste|ga41gq46h04igw4ogl4ngt4kga41"
    s = s & vbLf
    s = s & "Bozen|do1ad21jcs1bcn1pbu1sbl28ar2oam2jaq1tae1sad1z9d1y921t901g8s1a8z0pa90zao0ebd09bz0dd000cw0kd70od70xdo1a"
    s = s & vbLf
    s = s & "Trento|c71tcc1yc42aci2sbw32bu3fbf3caz3kak4ba34d9t3u9b40953v903f9b2n952b9e269d1yad1zae1saq1tam2jar2obl28bu1sc71t"
    s = s & vbLf
    s = s & "Venezia|dc5ycx6aci61ck5wcy5vd15jdc5y,ev3vf44hdj54dx4tdr4pd851d25icn5gcj50co4pcu4md64tdk4pdr4de54be53zef3tev3v"
    s = s & vbLf
    s = s & "Rovigo|di74d96oca6jbp6tb96oap66b56bb862c066cn61cx6adc5ydg6gdg69du6kdm71dj6tdi74"
    s = s & vbLf
    s = s & "Padova|ct4mcj58co5id25mcy5vc066b862b75pbo5pbp5abz4zbr4ic64cct4m"
    s = s & vbLf
    s = s & "Verona|ak4bb04xb35ebe5mb75pba67b56bae65a85v9k5h9k569f549f4l9w3wa34dak4b"
    s = s & vbLf
    s = s & "Vicenza|bu3fc33mbz3xc642c64cbr4ibz4zbp5abp5pbj5pb35eb04xak4bb53gbu3f"
    s = s & vbLf
    s = s & "Treviso|dk38dx3ve53ye54bdr4ddk4pd64tcr4hch4lc64cbz3wc63ocf3qcj3hdd34dk38"
    s = s & vbLf
    s = s & "Belluno|ec1eec1qe51re51ydt1zdd2jdr2xdk38dd34cj3hcf3qc33qbu3fbw33ci2sc42acc1yc71tcn1pct1bd21jdo1aec1e"
    s = s & vbLf
    MapData_it = Left$(s, Len(s) - 1)
End Function

Private Function MapData_jp() As String
    Dim s As String
    s = s & "1295|1091"
    s = s & vbLf
    s = s & "Hiroshima|bterc0euc6fic2frbyfnbvfvbrfwbsfpb5fzayfqaofxakfkaof9baf2bierbter"
    s = s & vbLf
    s = s & "Okayama|daejd6f9cqfgcvfgcrfmcific7fnbzercceecmeicteed1emdaej"
    s = s & vbLf
    s = s & "Shimane|bye3c0egbterbierbaf2asf5aifra9fta5fbb9efb8e8bse0bye3"
    s = s & vbLf
    s = s & "Tottori|daejd1emcteecmeicdeec3epbterc0egbye3c4e7d9e0dfegdaej"
    s = s & vbLf
    s = s & "Yamaguchi|akfmasg1algka7g69ogd9eg797gc9bfn9qfpa4fba9ftakfm"
    s = s & vbLf
    s = s & "Saga|88h18th38lhh8chi8fhr7xha80gw88h1"
    s = s & vbLf
    s = s & "Fukuoka|9lgt97h395hk8zhh8php8lhf8th388h18fgq8ngt8jgp90gc9dgb9bgi9lgt"
    s = s & vbLf
    s = s & "Kumamoto|8eic8fil86it87ic8eic,9qhx9cif9fiv8liu8yi68pi78xi38phr8uhj9chm9fhf9qhx"
    s = s & vbLf
    s = s & "Miyazaki|adi19njy90iz9fiv9cif9nhyadi1"
    s = s & vbLf
    s = s & "Ehime|ccg8cfggbvglboh0bgh1bjh8b8hgb9hsayhnb2hhayhdb5hcayh8b0h1aih6bagnbjg3btgcccg8"
    s = s & vbLf
    s = s & "Kagawa|dcfzcfg9cbfwczfpdcfz"
    s = s & vbLf
    s = s & "Kochi|d6gxd1hccqgzc7h1bohnbpi2b8i0b8hgbjh8bfh2boh0bvglcugjd6gx"
    s = s & vbLf
    s = s & "Oita|adi19rhx9fhf9chm95hk9ah0a4gqa7gz9yhaaehaaahhamhradi1"
    s = s & vbLf
    s = s & "Tokushima|d6gxcugjcfggcfg9dkfxdig8dpghd6gx"
    s = s & vbLf
    s = s & "Aichi|gxehh8ekgufbgbfggpf8gbf5gaeyg9fag4f7g6eqg0etfxeng0edgxeh"
    s = s & vbLf
    s = s & "Gifu|gycwgzdegodqgze5gxehgieig9ebg1edfxenflekfgdxfjdrg2dog1d1gmctgycw"
    s = s & vbLf
    s = s & "Ishikawa|gcc3g1cffzdcfid7fed1g1c7g0bigpbbgkbmg6bsgcc3"
    s = s & vbLf
    s = s & "Mie|g0etfqfbg7fng6fvfyfsfjg0f3goezghf9g8f8fpfefkf5f6fleyflekfrejg0et"
    s = s & vbLf
    s = s & "Nagano|i9cehwcsi6cviadlhvdihodqhlecgyekgze5godqgzdeh5cchbc5hicbi1c0i9ce"
    s = s & vbLf
    s = s & "Shizuoka|iiebisezimfcicfciceviieti9enhweyhqffgufbh8ekhlechodyhqeehyemi3e9iieb"
    s = s & vbLf
    s = s & "Toyama|h5ccgycwgmctg1d1g7c4gncdh0c2h5cc"
    s = s & vbLf
    s = s & "Hokkaido|m403n81bo51wo31zok1zol24op1zov28pb29py1opn2hq134pv33q638qj31pk3los3koa3snn4jnj52lv44lf46kw4kkm46kd45k44ml659ky5dkj58ka5njw5tjr5kjy50jj4mjl43k33wkd3kk537kb31l43dle36lb2klo28lu1blm0elp04m403"
    s = s & vbLf
    s = s & "Fukui|fzdcg0dqfidseuedeie8eje3eye3f6drf8dxf3dhfad3fzdc"
    s = s & vbLf
    s = s & "Hyōgo|dwfsdrfzdlfudzfedwfs,dtdxe1e5dwefefepegfae1fddef5d6f9d4eudfegd9e0dtdx"
    s = s & vbLf
    s = s & "Kyoto|eje3elebeyehexeuf6faeuf8edetefepdweee1e5dtdxe9dre7e3ece8eje3"
    s = s & vbLf
    s = s & "Nara|f6f9fefkf8fpf9g8ezghepggemg6etfyetf6f6f9"
    s = s & vbLf
    s = s & "Osaka|etf6erfqe3fvegfieeeuetf6"
    s = s & vbLf
    s = s & "Shiga|fgdxfmewf5f6euedfgdx"
    s = s & vbLf
    s = s & "Wakayama|eqfqeogfexggf5gpevh2e1gee7g1e3fueqfq"
    s = s & vbLf
    s = s & "Chiba|ksdtkce2k5eojxeojpezjiewjmeujieejwe1jmdyjhdbjxdnkfdlksdt"
    s = s & vbLf
    s = s & "Ibaraki|kpc8kfd3krdtkfdljxdnjgdbjdd5jzcvk2c5kacbkfc4kpc8"
    s = s & vbLf
    s = s & "Kanagawa|jje4jde7jeenj3eeineniiebirdxj5e5j8dzjje4"
    s = s & vbLf
    s = s & "Saitama|jed8jmdriadlird2jed8"
    s = s & vbLf
    s = s & "Tochigi|k2c5jzcvjed5j4d1j1c6jobtk2c5"
    s = s & vbLf
    s = s & "Tokyo|jmdrjje4j8dzj5e5ijdojmdr"
    s = s & vbLf
    s = s & "Yamanashi|iadlikdpiqe3iiebi3e9hyemhqeehodqhvdiiadl"
    s = s & vbLf
    s = s & "Akita|ku7gkj8nkn9ake9ejn91ju86jf7sjk7ujr7mjp77ks73ku7g"
    s = s & vbLf
    s = s & "Aomori|lq75kx7iku74jp77jm6yk36nk96ck267k660ki64kl6lkt6dl46jl660ko66ku5ml95wlh5slf6slq75"
    s = s & vbLf
    s = s & "Fukushima|kvaskzbjkwc2kpc8kfc4kacbjobtivc4iubfj9bbjgavjxb0k3axk3aokoaykvas"
    s = s & vbLf
    s = s & "Iwate|lo99l79kkn9akj8nks7ilq75m68flz92lo99"
    s = s & vbLf
    s = s & "Miyagi|kvaskoayk3aokg9zke9dkq9al79klo99lh9olja8lba1l1a3kvas"
    s = s & vbLf
    s = s & "Niigata|hzaji4aii1arhpawhtadi2a6hzaj,jgavj9bbiubfivc3ipbzi9cei0c0hicbhbc5h5cch0c2i3bhigavj4aej99ujma7jeacjcarjgav"
    s = s & vbLf
    s = s & "Yamagata|ke9dkg9yk3akk3axjdatjfacjma7j99ujn91ke9d"
    s = s & vbLf
    s = s & "Nagasaki|6ui06xi66ki76nhz6ui0,7zh783hk8fhr8bhu8mhy8ei98bhy7wia81i27rhs7thj7yhu87hw84hn7ohc7qh57zh7,7kf97ffu7afr7dfg7kf9"
    s = s & vbLf
    s = s & "Kagoshima|8rl88zld8rll8mlc8rl8,9el49bld96l99fkp9el4,90iy9kjp9djz9ik38ykh94k18vjo92jp93jh8tjr8vka8gk58cjx8kjp8eiy90iy"
    s = s & vbLf
    s = s & "Okinawa|68qj5pqx5sr45hrf5kqx5tqr5qqk5yqn66qa68qj,7vo47gok77od7to07vo4"
    s = s & vbLf
    s = s & "Gunma|ivc3j1c6izcjj5cmj0cxjed8ird2i9dhi6cvhwcthyckipbzivc3"
    s = s & vbLf
    MapData_jp = Left$(s, Len(s) - 1)
End Function

Public Function IlRegion(ByVal f As String) As String
    Dim s As String, p As Long, q As Long
    s = s & "balikesir:marmara;bilecik:marmara;bursa:marmara;canakkale:marmara;edirne:marmara;istanbul:marmara;kirklareli:marmara;kocaeli:marmara;sakarya:marmara;tekirdag:marmara;yalova:marmara;afyonkarahisar:ege;aydin:ege;denizli:ege;izmir:ege;kutahya:ege;manisa:ege;mugla:ege;usak:ege;adana:akdeniz;antalya:akdeniz;burdur:akdeniz;hatay:akdeniz;isparta:akdeniz;mersin:akdeniz;kahramanmaras:akdeniz;osmaniye:akdeniz;aksaray:ic anadolu;ankara:ic anadolu;cankiri:ic anadolu;eskisehir:ic anadolu;karaman:ic anadolu;kayseri:ic anadolu;kirikkale:ic anadolu;kirsehir:ic anadolu;konya:ic anadolu;nevsehir:ic anadolu;nigde:ic anadolu;sivas:ic anadolu;yozgat:ic anadolu;amasya:karadeniz;artvin:karadeniz;bartin:karadeniz;bayburt:karadeniz;bolu:karadeniz;corum:karadeniz;duzce:karadeniz;giresun:karadeniz;gumushane:karadeni"
    s = s & "z;karabuk:karadeniz;kastamonu:karadeniz;ordu:karadeniz;rize:karadeniz;samsun:karadeniz;sinop:karadeniz;tokat:karadeniz;trabzon:karadeniz;zonguldak:karadeniz;agri:dogu anadolu;ardahan:dogu anadolu;bingol:dogu anadolu;bitlis:dogu anadolu;elazig:dogu anadolu;erzincan:dogu anadolu;erzurum:dogu anadolu;hakkâri:dogu anadolu;igdir:dogu anadolu;kars:dogu anadolu;malatya:dogu anadolu;mus:dogu anadolu;tunceli:dogu anadolu;van:dogu anadolu;adiyaman:guneydogu anadolu;batman:guneydogu anadolu;diyarbakir:guneydogu anadolu;gaziantep:guneydogu anadolu;kilis:guneydogu anadolu;mardin:guneydogu anadolu;siirt:guneydogu anadolu;sanliurfa:guneydogu anadolu;sirnak:guneydogu anadolu"
    p = InStr(";" & s & ";", ";" & f & ":")
    If p = 0 Then Exit Function
    q = InStr(p + Len(f), s & ";", ";")
    IlRegion = Mid$(s, p + Len(f) + 1, q - p - Len(f) - 1)
End Function

