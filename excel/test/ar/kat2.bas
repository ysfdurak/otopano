
Private wvv As Object
Public Sub RunKat2(ByVal outPath As String)
    Dim wsH As Object, wsP As Object, sp As GSpec, ids As Variant, i As Long, p As Variant, list() As GSpec, n As Long, kk As Long, ok As Boolean, bad As Long, sp2 As GSpec, d As Date
    Open outPath For Output As #1
    On Error GoTo Bad
    K2TestMode True
    Set wvv = ActiveSheet
    Print #1, "PROF|" & ProfileActive()
    Set wsH = CalcSheet(ActiveWorkbook)
    Set wsP = BoardSheet(ActiveWorkbook)
    ids = Array("dot;Şehir;;;Tutar;;sum", "bottleneck;Kategori;;;Tutar;;mean", "spectrum;Durum;;;;;count", "marimekko;Şehir;Kanal;;Tutar;;sum", "butterfly;Kategori;;;Tutar;Hedef;sum", "targetActual;Şehir;;;Tutar;Hedef;sum", "varwidth;Kanal;;;Tutar;Hedef;sum", "arrow;Kanal;;;Tutar;Hedef;sum", "deltaWf;Şehir;;;Tutar;Hedef;sum", "ring;;;;Tutar;Hedef;sum", "thermo;;;;Tutar;Hedef;sum", "stepDelta;Tarih;;;Tutar;;sum", "forecast;Tarih;;;Tutar;;sum", "control;Tarih;;;Tutar;;sum", "roll12;Tarih;;;Tutar;;sum", "bump;Tarih;Kanal;;Tutar;;sum", "gantt;Görev;Tarih;Bitiş;;;", "milestone;Görev;Tarih;;;;", "density;;;;Tutar;;", "ecdf;;;;Tutar;;", "regScatter;Tutar;;;Hedef;;", "genAge;Cinsiyet;;;Yaş;;")
    For i = 0 To UBound(ids)
        p = Split(ids(i), ";")
        ResetSpec sp
        sp.Kind = "k2"
        sp.K = p(0)
        sp.X = p(1)
        sp.X2 = p(2)
        sp.X3 = p(3)
        sp.Y = p(4)
        sp.Y2 = p(5)
        sp.Agg = p(6)
        K2Place wsP, wsH, sp, 0, 0, 100, 100
        Print #1, "H|" & sp.K & "|" & mKB & "|" & mKN & "|" & mKC
    Next i
    Print #1, "NOT|" & mKNote
    ' Sayfalar ve KPI
    ids = Array("corr;;;;;;", "season;Tarih;;;Tutar;;sum", "smallMult;Tarih;Kanal;;Tutar;;sum", "kpiSeg;;;;Tutar;Hedef;sum", "kpiDuo;;;;Tutar;Hedef;sum", "kpiBars;;;;Tutar;;sum", "genCard;Cinsiyet;;;;;count", "genPicto;Cinsiyet;;;;;count")
    For i = 0 To UBound(ids)
        p = Split(ids(i), ";")
        ResetSpec sp
        sp.Kind = "k2"
        sp.K = p(0)
        sp.X = p(1)
        sp.X2 = p(2)
        sp.Y = p(4)
        sp.Y2 = p(5)
        sp.Agg = p(6)
        wvv.Activate
        K2Place wsP, wsH, sp, 0, 0, 100, 100
    Next i
    ' Harita eslesme
    Dim w As Long, h As Long, keys(1 To 3) As String, vv(1 To 3) As Double, fnd As Boolean, lbl As String, v As Double, ln As Variant
    Print #1, "FIT|" & GeoFitShare(mPVals(ProfileIndex("Şehir")), "tr") & "|" & GeoFitShare(mPVals(ProfileIndex("Eyalet")), "us") & "|" & GeoFitShare(mPVals(ProfileIndex("Land")), "de") & "|" & GeoFitShare(mPVals(ProfileIndex("Kanal")), "tr")
    ln = MapHeader("de", w, h)
    Print #1, "MH|" & w & "|" & h & "|" & (UBound(ln) + 1) & "|" & Left$(ln(0), 40)
    keys(1) = "marmara"
    vv(1) = 11
    keys(2) = "ankara"
    vv(2) = 22
    keys(3) = "ege"
    vv(3) = 33
    v = MapValueOf("tr", "İstanbul", keys, vv, 3, fnd, lbl)
    Print #1, "REG|" & v & "|" & fnd
    v = MapValueOf("tr", "Ankara", keys, vv, 3, fnd, lbl)
    Print #1, "REG|" & v & "|" & fnd
    v = MapValueOf("tr", "Aydın", keys, vv, 3, fnd, lbl)
    Print #1, "REG|" & v & "|" & fnd
    Print #1, "ILR|" & IlRegion("izmir") & "|" & IlRegion("diyarbakir") & "|" & IlRegion("yok")
    ' Birim
    Print #1, "PAT|" & PatternHit("Kod AB-12 x", "??-##") & "|" & PatternHit("a", "##") & "|" & DedupeList("a, b,a ,c", ",") & "|" & ParseTrDate("31.02.2026", d) & "|" & ParseTrDate("25.03.26", d) & "|" & Format$(d, "yyyy-mm-dd") & "|" & GenderSide("KADIN") & GenderSide("erkek") & GenderSide("x")
    ' Sablon, rapor
    ids = Array("pazarlama", "musteri", "uretim", "proje", "satinalma")
    For i = 0 To 4
        wvv.Activate
        K2Sablon CStr(ids(i))
    Next i
    ids = Array("satis", "finans", "ik", "stok", "projerap", "genelrap")
    For i = 0 To 5
        wvv.Activate
        K2Rapor CStr(ids(i)), "Z" & i
        Print #1, "RAPOR|" & ids(i) & "|" & ActiveSheet.Name
    Next i
    wvv.Activate
    ok = ProfileActive()
    n = EnumSpecs(list)
    Dim kinds As String
    For i = 1 To n
        If list(i).Kind = "k2" Then
            kk = kk + 1
            If Not SpecFromKey(SpecKey(list(i)), sp2) Then
                bad = bad + 1
            ElseIf sp2.X3 <> list(i).X3 Then
                bad = bad + 1
            End If
            If InStr(kinds, ";" & list(i).K & ";") = 0 Then kinds = kinds & ";" & list(i).K & ";"
            If Len(SpecText(list(i))) = 0 Or Len(SpecHay(list(i))) = 0 Then bad = bad + 1
        End If
    Next i
    Print #1, "LISTE|" & n & "|" & kk & "|" & bad & "|" & kinds
    ' Komutlar
    QSet "5": wvv.Activate
    wvv.Range("K2").Select
    Print #1, "END"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA: " & Err.Number & " " & Err.Description & " satir " & Erl
    Close #1
End Sub

Private Sub Go2(ByVal addr As String, ByVal q As String, ByVal cmd As String)
    wvv.Activate
    wvv.Range(addr).Select
    QSet q
    Print #1, "RUN " & cmd
    Select Case cmd
        Case "F_CumleDuzeni": F_CumleDuzeni
        Case "F_BasaSona": F_BasaSona
        Case "F_Iceriyor": F_Iceriyor
        Case "F_TarihKontrol": F_TarihKontrol
        Case "F_YilCeyrek": F_YilCeyrek
        Case "F_AyBasi": F_AyBasi
        Case "F_HareketliOrt": F_HareketliOrt
        Case "F_OncekiFark": F_OncekiFark
        Case "F_ZPuani": F_ZPuani
        Case "F_Aykiri": F_Aykiri
        Case "F_Olcekle": F_Olcekle
        Case "F_YuzdelikSira": F_YuzdelikSira
        Case "F_EnBuyugeOran": F_EnBuyugeOran
        Case "F_GrupSay": F_GrupSay
        Case "F_AralikGrubu": F_AralikGrubu
        Case "F_GrupPay": F_GrupPay
        Case "F_GrupSira": F_GrupSira
        Case "F_GrupBirikimli": F_GrupBirikimli
        Case "F_Oran": F_Oran
        Case "X_DesenBul": X_DesenBul
        Case "X_HucreTekrar": X_HucreTekrar
        Case "X_GrupOzet": X_GrupOzet
        Case "X_CokluArama": X_CokluArama
        Case "X_SayfalarBirlestir": X_SayfalarBirlestir
        Case "X_FormulHaritasi": X_FormulHaritasi
        Case "X_FormulMetin": X_FormulMetin
        Case "X_SayfaListe": X_SayfaListe
        Case "X_KorumaOzeti": X_KorumaOzeti
        Case "X_KopruListe": X_KopruListe
        Case "X_YorumListe": X_YorumListe
        Case "X_TarihHiyerarsi": X_TarihHiyerarsi
    End Select
End Sub

Public Sub RunKat3(ByVal outPath As String)
    Open outPath For Output As #1
    On Error GoTo Bad
    Set wvv = ActiveSheet
    Go2 "I2", "", "F_CumleDuzeni"
    Go2 "I2", "<~>", "F_BasaSona"
    Go2 "I2", "as", "F_Iceriyor"
    Go2 "A2", "", "F_TarihKontrol"
    Go2 "A2", "", "F_YilCeyrek"
    Go2 "A2", "", "F_AyBasi"
    Go2 "N2", "3", "F_HareketliOrt"
    Go2 "N2", "", "F_OncekiFark"
    Go2 "N2", "", "F_ZPuani"
    Go2 "N2", "", "F_Aykiri"
    Go2 "N2", "", "F_Olcekle"
    Go2 "N2", "", "F_YuzdelikSira"
    Go2 "N2", "", "F_EnBuyugeOran"
    Go2 "H2", "", "F_GrupSay"
    Go2 "N2", "1000", "F_AralikGrubu"
    Go2 "N2", "Veri!H2", "F_GrupPay"
    Go2 "N2", "Veri!H2", "F_GrupSira"
    Go2 "N2", "Veri!H2", "F_GrupBirikimli"
    Go2 "N2", "Veri!O2", "F_Oran"
    Go2 "I2", "as*", "X_DesenBul"
    Go2 "I2", ",", "X_HucreTekrar"
    Go2 "A2", "", "X_TarihHiyerarsi"
    Print #1, "HEAD " & wvv.Name
    Go2 "A2", "2~1", "X_GrupOzet"
    Go2 "A2", "2", "X_SayfalarBirlestir"
    Go2 "A2", "", "X_FormulHaritasi"
    Go2 "A2", "", "X_SayfaListe"
    Go2 "A2", "", "X_KorumaOzeti"
    Go2 "A2", "", "X_FormulMetin"
    Print #1, "END"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA: " & Err.Number & " " & Err.Description & " satir " & Erl
    Close #1
End Sub
