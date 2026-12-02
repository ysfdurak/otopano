
Private wvv As Object

Public Sub RunKat(ByVal outPath As String, ByVal dir1 As String)
    Dim wsH As Object, wsP As Object, sp As GSpec, ids As Variant, i As Long, p As Variant, list() As GSpec, n As Long, kk As Long, cnt As Variant, txts As Variant, ok As Boolean
    Open outPath For Output As #1
    On Error GoTo Bad
    K2TestMode True
    Set wvv = ActiveSheet
    Print #1, "AKTIF|" & wvv.Name
    wvv.Activate
    ActiveSheet.Range("A2").Select
    Print #1, "PROF|" & ProfileActive()
    Set wsH = CalcSheet(ActiveWorkbook)
    Set wsP = BoardSheet(ActiveWorkbook)
    ' Yardımcı tablolar
    ids = Array("lollipop;Kategori;;Tutar;;sum", "funnel;Şehir;;Tutar;;sum", "treemap;Şehir;;Tutar;;sum", "pareto;Şehir;;Tutar;;sum", "waterfall;Şehir;;Tutar;;sum", "cumul;Tarih;;Tutar;;sum", "moving;Tarih;;Tutar;;sum", "tLine;Tarih;;Tutar;;mean", "yoy;Tarih;;Tutar;;sum", "slope;Kategori;Tarih;Tutar;;sum", "sunburst;Şehir;Kanal;Tutar;;sum", "scatterL;Tutar;;Adet;;", "bubble;Kategori;;Tutar;Hedef;sum", "bullet;Kategori;;Tutar;Hedef;sum", "dumbbell;Kategori;;Tutar;Hedef;sum", "variance;Kategori;;Tutar;Hedef;sum", "combo;Tarih;;Tutar;Hedef;sum", "gauge;;;Tutar;Hedef;sum", "box;Kategori;;Tutar;;mean", "tBar;Kanal;;;;count")
    For i = 0 To UBound(ids)
        p = Split(ids(i), ";")
        ResetSpec sp
        sp.Kind = "k2"
        sp.K = p(0)
        sp.X = p(1)
        sp.X2 = p(2)
        sp.Y = p(3)
        sp.Y2 = p(4)
        sp.Agg = p(5)
        K2Helper wsH, sp
        If mKC = 0 Then mKC = 2
        Print #1, "H|" & sp.K & "|" & mKB & "|" & mKN & "|" & mKC
    Next i
    ' KPI
    ids = Array("kpiBig;;;Tutar;;sum", "kpiDelta;;;Tutar;;sum", "kpiSpark;;;Tutar;;sum", "kpiTarget;;;Tutar;Hedef;sum", "kpiProg;;;Tutar;Hedef;sum", "kpiTop;Şehir;;Tutar;;sum", "kpiLow;Şehir;;Tutar;;sum", "kpiStrip;;;Tutar;;sum", "calendar;Tarih;;Tutar;;sum", "sparkT;Kanal;Tarih;Tutar;;sum")
    For i = 0 To UBound(ids)
        p = Split(ids(i), ";")
        ResetSpec sp
        sp.Kind = "k2"
        sp.K = p(0)
        sp.X = p(1)
        sp.X2 = p(2)
        sp.Y = p(3)
        sp.Y2 = p(4)
        sp.Agg = p(5)
        wvv.Activate
        K2Place wsP, wsH, sp, 0, 0, 100, 100
    Next i
    ' Şablonlar
    ids = Array("genel", "yonetim", "satis", "finans", "operasyon", "ik", "stok", "bolge")
    For i = 0 To 7
        wvv.Activate
        ActiveSheet.Range("A2").Select
        K2Sablon CStr(ids(i))
    Next i
    ' Raporlar
    ids = Array("yonetim", "aylik", "donem", "enler", "kirilim", "ozet", "hedef", "kalite")
    For i = 0 To 7
        wvv.Activate
        ActiveSheet.Range("A2").Select
        K2Rapor CStr(ids(i)), "R" & i
        Print #1, "RAPOR|" & ids(i) & "|" & ActiveSheet.Name
    Next i
    ' Liste
    wvv.Activate
    ActiveSheet.Range("A2").Select
    ok = ProfileActive()
    n = EnumSpecs(list)
    kk = 0
    Dim sp2 As GSpec, bad As Long, tt As String
    For i = 1 To n
        If list(i).Kind = "k2" Then
            kk = kk + 1
            If Not SpecFromKey(SpecKey(list(i)), sp2) Then bad = bad + 1
            tt = SpecText(list(i))
            tt = SpecHay(list(i))
        End If
    Next i
    Print #1, "LISTE|" & n & "|" & kk & "|" & bad
    ' Harita dönüşümü
    ResetSpec sp
    sp.Kind = "map"
    sp.X = "Şehir"
    sp.Y = "Tutar"
    sp.Agg = "sum"
    K2MapOffline sp
    Print #1, "MAP1|" & sp.Kind & "|" & sp.K
    ResetSpec sp
    sp.Kind = "map"
    sp.X = "Kanal"
    sp.Agg = "count"
    K2MapOffline sp
    Print #1, "MAP2|" & sp.Kind
    Print #1, "HARD|" & HardNumbers("=A1*1.18+B$2-SUM(C3:C9)*12") & "|" & HardNumbers("=IF(A1=""x12"",0,1)") & "|" & HardNumbers("=LOG10(A1)+'Sayfa 22'!B2") & "|" & HardNumbers("=ROUND(A1,2)")
    Print #1, "VOL|" & VolatileIn("=NOW()+RAND()") & "|" & VolatileIn("=SUM(A1)") & "|" & VolatileIn("=OFFSET(A1,1,1)")
    ' QR ve barkod
    txts = Array("Merhaba", "https://ornek.com/ürün?id=123&şehir=İstanbul", "1234567890", String(150, "a"), String(400, "ş"), String(1200, "x"))
    For i = 0 To UBound(txts)
        QrToBmp CStr(txts(i)), dir1 & "/qr" & i & ".bmp", 3
    Next i
    txts = Array("ABC-123", "12345678", "1234567", "Otopano 2026", "a")
    For i = 0 To UBound(txts)
        ok = BarToBmp(CStr(txts(i)), dir1 & "/bar" & i & ".bmp", 2, 60)
        Print #1, "BAR|" & i & "|" & ok
    Next i
    ok = BarToBmp("şehir", dir1 & "/barx.bmp", 2, 60)
    Print #1, "BARTR|" & ok
    ' Otomatik secim
    Dim cat As Variant, ci As Long, sa As GSpec, miss As String, nOk As Long, msgs As String, pp As Variant
    cat = K2Catalog()
    ActiveWorkbook.Worksheets(1).Activate
    For ci = 0 To UBound(cat)
        pp = Split(cat(ci), "|")
        ResetSpec sa
        miss = ""
        If K2AutoSpec(sa, CStr(pp(0)), miss) Then
            nOk = nOk + 1
            Print #1, "OTO|" & pp(0) & "|" & sa.X & "|" & sa.X2 & "|" & sa.X3 & "|" & sa.Y & "|" & sa.Y2 & "|" & sa.Agg
        Else
            msgs = msgs & pp(0) & "=" & miss & ";"
        End If
    Next ci
    Print #1, "OTOSAY|" & nOk & "|" & msgs
    ' Sekme
    ok = ZipInjectRibbon(dir1 & "/in.xlsx", dir1 & "/out.xlam")
    Print #1, "ZIP|" & ok
    Dim f As Integer
    f = FreeFile
    Open dir1 & "/ribbon.xml" For Output As #f
    Print #f, RibbonXml()
    Close #f
    Print #1, "CMD|" & (UBound(CommandList()) + 1)
    Print #1, "GORUNUR|" & VisibleCommandCount()
    QSet "1~1"
    ok = PickFromList()
    Print #1, "LISTE1|" & ok
    Dim vgr As Variant, vitems As Variant, ii As Long, vis As Variant, gg As Variant, jj As Long, sumHid As Long, ss As String
    vgr = MenuGroups()
    vitems = CommandList()
    For ii = 0 To UBound(vgr)
        gg = Split(vgr(ii), "|")
        vis = VisibleInRange(vitems, CLng(gg(1)), CLng(gg(2)))
        If vis(0) = 0 Then ss = ss & gg(0) & ";"
    Next ii
    Print #1, "BOSGRUP|" & ss
    Dim mg As Variant, fnd() As String, qs As Variant, nn As Long
    mg = MergedGroups()
    ss = ""
    For ii = 0 To UBound(mg)
        ss = ss & Split(mg(ii), "|")(0) & ";"
    Next ii
    Print #1, "MENU|" & ss
    qs = Array("barkod", "boş satır", "duseyara", "gantt", "pasta", "harita almanya", "zzzz", "topla")
    For ii = 0 To UBound(qs)
        nn = CommandMatches(CStr(qs(ii)), fnd)
        ss = ""
        If nn > 0 Then ss = Split(fnd(1), "|")(1)
        Print #1, "ARA|" & qs(ii) & "|" & nn & "|" & ss
    Next ii
    Print #1, "END"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA: " & Err.Number & " " & Err.Description & " satir " & Erl
    Close #1
End Sub

Public Sub RunAud(ByVal outPath As String)
    Open outPath For Output As #1
    On Error GoTo Bad
    Set wvv = ActiveSheet
    wvv.Activate
    K2TestMode True
    X_GomuluSabit
    Print #1, "A1 " & ActiveSheet.Name
    X_Volatile
    X_EnUzun
    X_HataOzeti
    X_GizliSayfaListe
    X_AdListesi
    Print #1, "END"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA: " & Err.Number & " " & Err.Description
    Close #1
End Sub
