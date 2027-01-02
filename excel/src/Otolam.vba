Attribute VB_Name = "Otolam"
Option Explicit
' ---------- Excel sürümü, makrosuz formül paketi (=OTO.), eski Excel uyumu ----------
' Sürüm adına bakılmaz: Excel'e küçük bir formül hesaplatılır, çalışan özellik kullanılır.
Private mCapDone As Boolean
Private mCapDyn As Boolean
Private mCapLam As Boolean
Private mCapRgx As Boolean

Private Function CapEval(ByVal f As String) As Double
    Dim v As Variant
    CapEval = -999
    On Error Resume Next
    v = Application.Evaluate(f)
    If Err.Number <> 0 Then Err.Clear: Exit Function
    If IsArray(v) Then Exit Function
    If IsError(v) Then Exit Function
    If VarType(v) = vbBoolean Then
        If v Then CapEval = 1 Else CapEval = 0
    ElseIf IsNumeric(v) Then
        CapEval = CDbl(v)
    End If
End Function

' "dyn": BENZERSİZ/FİLTRE (Excel 2021+), "lam": LAMBDA (Excel 2024 ve 365), "rgx": REGEX (Excel 365)
Public Function FxCap(ByVal what As String) As Boolean
    If Not mCapDone Then
        mCapDyn = (CapEval("=ROWS(UNIQUE({1;1;2}))") = 2)
        If mCapDyn Then mCapLam = (CapEval("=LAMBDA(x,x+1)(1)") = 2)
        If mCapLam Then mCapRgx = (CapEval("=IF(REGEXTEST(""ab1"",""[0-9]""),1,0)") = 1)
        mCapDone = True
    End If
    Select Case what
        Case "dyn": FxCap = mCapDyn
        Case "lam": FxCap = mCapLam
        Case "rgx": FxCap = mCapRgx
    End Select
End Function

Public Function OldExcelMode() As Boolean
    Dim s As String
    On Error Resume Next
    s = GetSetting("Otopano", "Ayar", "EskiExcel", "0")
    OldExcelMode = (s = "1")
End Function

' Yeni fonksiyon yalnız bu Excel'de çalışıyorsa ve eski Excel modu kapalıysa kullanılır
Public Function UseModern(ByVal what As String) As Boolean
    If OldExcelMode() Then Exit Function
    UseModern = FxCap(what)
End Function

Private Function YesNoTr(ByVal b As Boolean) As String
    If b Then YesNoTr = "var" Else YesNoTr = "yok"
End Function

' Yalnız sürümler sayfasını açar; eklenti internete bağlanmaz, sürümü kendisi denetlemez (kurum güvenlik yazılımına takılmasın).
Public Sub X_YeniSurum()
    Const SAYFA As String = "https://github.com/ysfdurak/otopano/releases"
    If MsgBox(T2("Sizdeki sürüm: ", "Your version: ") & OtoSurumNo() & vbCrLf & vbCrLf & _
        T2("Sürümler sayfası tarayıcıda açılacak. Oradaki numara daha büyükse yeni sürüm var.", "The releases page will open in your browser. If the number there is higher, there is a new version."), _
        vbOKCancel + vbInformation, "Otopano") <> vbOK Then Exit Sub
    On Error GoTo Fail
    ThisWorkbook.FollowHyperlink SAYFA
    Exit Sub
Fail:
    MsgBox T2("Tarayıcı açılamadı. Adres: ", "The browser could not be opened. Address: ") & SAYFA, vbInformation, "Otopano"
End Sub

Public Sub X_ExcelSurumu()
    Dim s As String, onNow As Boolean
    On Error GoTo Fail
    onNow = OldExcelMode()
    s = "Bu Excel'de:" & vbCrLf & _
        "  Taşan diziler (BENZERSİZ, FİLTRE): " & YesNoTr(FxCap("dyn")) & vbCrLf & _
        "  LAMBDA ve =OTO. formül paketi: " & YesNoTr(FxCap("lam")) & vbCrLf & _
        "  Desen fonksiyonları (REGEX): " & YesNoTr(FxCap("rgx")) & vbCrLf & vbCrLf
    If FxCap("dyn") Then
        s = s & "Eski Excel modu şu an " & IIf(onNow, "AÇIK", "KAPALI") & "." & vbCrLf & _
            "Açıkken Otopano yalnız Excel 2010'da da çalışan formüller yazar. Dosyayı eski Excel kullananlarla paylaşacaksan aç." & vbCrLf & vbCrLf & _
            IIf(onNow, "Kapatayım mı?", "Açayım mı?")
        If AskYesUI(s) Then
            On Error Resume Next
            SaveSetting "Otopano", "Ayar", "EskiExcel", IIf(onNow, "0", "1")
            On Error GoTo Fail
            Say "Eski Excel modu " & IIf(onNow, "kapandı.", "açıldı.")
        End If
    Else
        Say s & "Otopano bu Excel'de bütün komutları klasik formüllerle çalıştırır. Yapman gereken bir şey yok."
    End If
    Exit Sub
Fail:
    Oops
End Sub

' ---------- Formül paketi ----------

Private Function LamIndex(ByVal d As Variant, ByVal nm As String) As Long
    Dim i As Long
    For i = LBound(d) To UBound(d)
        If d(i)(0) = nm Then LamIndex = i: Exit Function
    Next i
End Function

Public Function LamNeed(ByVal f As String) As String
    If InStr(1, f, "REGEX", vbTextCompare) > 0 Then LamNeed = "rgx" Else LamNeed = "lam"
End Function

' Komutların hücreye yazdığı canlı formül: =LAMBDA(metin,GÖVDE) -> LET(metin,{x},GÖVDE)
Public Function LamInlineFormula(ByVal fn As String) As String
    Dim nm As String, d As Variant, i As Long, f As String, head As String
    Select Case fn
        Case "email": nm = "OTO.EPOSTA"
        Case "phone": nm = "OTO.TELEFON"
        Case "url": nm = "OTO.LINK"
        Case "number": nm = "OTO.SAYI"
    End Select
    If Len(nm) = 0 Then Exit Function
    d = LamDefs()
    i = LamIndex(d, nm)
    If i = 0 Then Exit Function
    f = d(i)(2)
    head = "=LAMBDA(metin,"
    If Left$(f, Len(head)) <> head Then Exit Function
    LamInlineFormula = "LET(metin,{x}," & Mid$(f, Len(head) + 1)
End Function

Private Function LamTokOk(ByVal x As Variant, ByVal tok As String) As Boolean
    If IsError(x) Then Exit Function
    If IsEmpty(x) Then LamTokOk = (tok = ""): Exit Function
    Select Case VarType(x)
        Case vbBoolean
            LamTokOk = (tok = IIf(x, "TRUE", "FALSE"))
        Case vbString
            LamTokOk = (CStr(x) = tok)
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbDate, vbDecimal
            If Len(tok) = 0 Then Exit Function
            If InStr("-0123456789.", Left$(tok, 1)) = 0 Then Exit Function
            LamTokOk = (Abs(CDbl(x) - Val(tok)) < 0.000001)
    End Select
End Function

' Beklenen: satırlar ";" sütunlar "," ile
Public Function LamSame(ByVal v As Variant, ByVal expect As String) As Boolean
    Dim rows As Variant, cells As Variant, i As Long, j As Long, r0 As Long, c0 As Long, nR As Long, nC As Long, two As Boolean
    If Not IsArray(v) Then
        LamSame = LamTokOk(v, expect)
        Exit Function
    End If
    rows = Split(expect, ";")
    r0 = LBound(v, 1)
    two = True
    On Error Resume Next
    c0 = LBound(v, 2)
    If Err.Number <> 0 Then two = False: Err.Clear
    On Error GoTo 0
    If two Then
        nR = UBound(v, 1) - r0 + 1
        nC = UBound(v, 2) - c0 + 1
    Else
        nR = 1
        nC = UBound(v, 1) - r0 + 1
    End If
    If nR <> UBound(rows) + 1 Then Exit Function
    For i = 0 To nR - 1
        cells = Split(rows(i), ",")
        If UBound(cells) + 1 <> nC Then Exit Function
        For j = 0 To nC - 1
            If two Then
                If Not LamTokOk(v(r0 + i, c0 + j), cells(j)) Then Exit Function
            Else
                If Not LamTokOk(v(r0 + j), cells(j)) Then Exit Function
            End If
        Next j
    Next i
    LamSame = True
End Function

Private Sub LamWriteSample(ByVal ws As Object)
    Dim s As Variant, i As Long, j As Long
    s = LamSample()
    For i = LBound(s) To UBound(s)
        For j = 0 To UBound(s(i))
            If Len(CStr(s(i)(j))) > 0 Then ws.Cells(i, j + 1).Value = s(i)(j)
        Next j
    Next i
    ws.Range("C2:C" & UBound(s)).NumberFormat = OtoDF()
    ws.Range("A1:F1").Font.Bold = True
End Sub

' Paketi kitaba ekler, Excel'de tek tek sınar, çalışmayanı siler. Dönüş: kurulan sayı.
Public Function LamInstall(ByVal wb As Object, ByVal testWs As Object, ByRef okList As String, ByRef badList As String, ByRef skipList As String) As Long
    Dim d As Variant, i As Long, nm As String, ws As Object, tmp As Boolean, v As Variant, n As Long, ok As Boolean, nmObj As Object
    d = LamDefs()
    For i = LBound(d) To UBound(d)
        nm = d(i)(0)
        If Not FxCap(LamNeed(d(i)(2))) Then
            skipList = skipList & nm & " "
        Else
            On Error Resume Next
            wb.Names.Add Name:=nm, RefersTo:=d(i)(2)
            If Err.Number <> 0 Then
                Err.Clear
                badList = badList & nm & " "
            Else
                Set nmObj = wb.Names(nm)
                nmObj.Comment = Left$(d(i)(3) & " (" & d(i)(1) & ")", 255)
                Err.Clear
            End If
            On Error GoTo 0
        End If
    Next i
    ' Kendi kendini sına
    If testWs Is Nothing Then
        Set ws = wb.Worksheets.Add
        tmp = True
        LamWriteSample ws
    Else
        Set ws = testWs
    End If
    For i = LBound(d) To UBound(d)
        nm = d(i)(0)
        If InStr(" " & skipList & badList, " " & nm & " ") = 0 Then
            ok = False
            On Error Resume Next
            v = ws.Evaluate("=" & d(i)(4))
            If Err.Number = 0 Then ok = LamSame(v, d(i)(5))
            Err.Clear
            If Not ok Then
                wb.Names(nm).Delete
                Err.Clear
                badList = badList & nm & " "
            Else
                n = n + 1
                If d(i)(6) <> "Yardımcı" Then okList = okList & "=" & nm & "(" & d(i)(1) & ")" & vbCrLf
            End If
            On Error GoTo 0
        End If
    Next i
    If tmp Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
    End If
    LamInstall = n
End Function

Private Function LamReport(ByVal n As Long, ByVal okList As String, ByVal badList As String, ByVal skipList As String) As String
    Dim s As String
    s = n & " formül eklendi. Hücreye =OTO. yazınca liste açılır." & vbCrLf & vbCrLf & okList
    If Len(skipList) > 0 Then s = s & vbCrLf & "Bu Excel'de olmayan özellik gerektirdiği için eklenmedi (Excel 365 gerekir): " & Trim$(skipList) & vbCrLf
    If Len(badList) > 0 Then s = s & vbCrLf & "Sınamada çalışmadığı için kaldırıldı: " & Trim$(badList) & vbCrLf & "Bu adları bana iletirsen düzeltirim." & vbCrLf
    LamReport = s
End Function

Private Function LamNoLambdaText() As String
    LamNoLambdaText = "Bu Excel sürümünde LAMBDA yok (Excel 2024 veya Microsoft 365 gerekir)." & vbCrLf & vbCrLf & _
        "Aynı işleri Otopano menüsündeki komutlar yapar:" & vbCrLf & _
        "  E-posta, telefon, sayı ayıkla, maskele: Ayıkla ve maskele" & vbCrLf & _
        "  Türkçe büyük/küçük harf, sayıyı yazıyla: Metin ve Sayı menüleri" & vbCrLf & _
        "  Grup özeti, ABC, çapraz tablo: Birleştir ve özetle, Raporlar" & vbCrLf & _
        "  Tekrarlar ve iki liste farkı: Karşılaştır, Eşleşme kontrolü"
End Function

Public Sub X_FormulPaketi()
    Dim wb As Object, okL As String, badL As String, skL As String, n As Long
    On Error GoTo Fail
    If Not FxCap("lam") Then Say LamNoLambdaText(): Exit Sub
    If OldExcelMode() Then
        If Not AskYesUI("Eski Excel modu açık. =OTO. formülleri eski Excel'de #AD? hatası verir. Yine de ekleyeyim mi?") Then Exit Sub
    End If
    Set wb = Application.ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    n = LamInstall(wb, Nothing, okL, badL, skL)
    Say LamReport(n, okL, badL, skL)
    Exit Sub
Fail:
    Oops
End Sub

' Makrosuz .xlsx: formüller, kılavuz sayfası ve canlı örnekler
Public Sub X_FormulDosyasi()
    Dim wb As Object, g As Object, dws As Object, d As Variant, i As Long, r As Long, okL As String, badL As String, skL As String, n As Long, p As Variant, col As Long, w As Long, nm As String, st As String, f As String
    On Error GoTo Fail
    If Not FxCap("lam") Then Say LamNoLambdaText(): Exit Sub
    p = Application.GetSaveAsFilename("Otopano_Formuller.xlsx", "Excel Dosyası (*.xlsx),*.xlsx", , "Formül dosyasını nereye kaydedeyim?")
    If VarType(p) = vbBoolean Then Exit Sub
    Application.ScreenUpdating = False
    Set wb = Application.Workbooks.Add
    Do While wb.Worksheets.Count > 1
        Application.DisplayAlerts = False
        wb.Worksheets(wb.Worksheets.Count).Delete
        Application.DisplayAlerts = True
    Loop
    Set g = wb.Worksheets(1)
    g.Name = "Otopano formülleri"
    Set dws = wb.Worksheets.Add(After:=g)
    dws.Name = "Örnek veri"
    LamWriteSample dws
    n = LamInstall(wb, dws, okL, badL, skL)
    d = LamDefs()
    g.Range("A1").Value = "Otopano formül paketi"
    g.Range("A1").Font.Bold = True
    g.Range("A1").Font.Size = 14
    g.Range("A2").Value = "Bu dosyada makro yok. Formüller Formüller > Ad Yöneticisi'nde durur. Başka kitapta kullanmak için bu sayfayı o kitaba kopyala ya da eklentideki 'Formül paketini bu kitaba ekle' komutunu çalıştır."
    g.Range("A4:E4").Value = Array("Konu", "Formül", "Ne yapar", "Örnek", "Sonuç")
    g.Range("A4:E4").Font.Bold = True
    r = 5
    col = 8
    For i = LBound(d) To UBound(d)
        If d(i)(6) <> "Yardımcı" Then
            nm = d(i)(0)
            g.Cells(r, 1).Value = d(i)(6)
            g.Cells(r, 2).Value = "'=" & nm & "(" & d(i)(1) & ")"
            g.Cells(r, 3).Value = "'" & d(i)(3)
            g.Cells(r, 4).Value = "'=" & d(i)(4)
            If InStr(" " & skL & badL, " " & nm & " ") > 0 Then
                If InStr(" " & skL, " " & nm & " ") > 0 Then st = "Bu Excel'de yok (Excel 365 gerekir)" Else st = "Sınamada çalışmadı"
                g.Cells(r, 5).Value = st
            ElseIf d(i)(6) = "Tablo" Then
                ' Tablo sonuçları örnek veri sayfasında yan yana
                w = UBound(Split(Split(d(i)(5), ";")(0), ",")) + 1
                dws.Cells(1, col).Value = nm
                dws.Cells(1, col).Font.Bold = True
                dws.Cells(2, col).Formula2 = "=" & d(i)(4)
                g.Hyperlinks.Add Anchor:=g.Cells(r, 5), Address:="", SubAddress:="'Örnek veri'!" & dws.Cells(2, col).Address(False, False), TextToDisplay:="Sonucu gör (Örnek veri, " & dws.Cells(2, col).Address(False, False) & ")"
                col = col + w + 1
            Else
                f = "=" & d(i)(4)
                g.Cells(r, 5).Formula2 = f
            End If
            r = r + 1
        End If
    Next i
    g.Columns("A:E").AutoFit
    g.Columns("C").ColumnWidth = 44
    g.Columns("D").ColumnWidth = 44
    dws.UsedRange.Columns.AutoFit
    g.Activate
    Application.ScreenUpdating = True
    wb.SaveAs Filename:=CStr(p), FileFormat:=51
    Say "Makrosuz formül dosyası hazır: " & CStr(p) & vbCrLf & vbCrLf & LamReport(n, "", badL, skL) & vbCrLf & "Bu dosyayı makroya izin vermeden açabilir ve paylaşabilirsin. Formüller yalnız Excel 2024 ve Microsoft 365'te çalışır."
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Application.DisplayAlerts = True
    Oops
End Sub

' ---------- Eski Excel uyumluluk denetimi ----------

' Fonksiyon|ilk sürüm. "OTO." adları LAMBDA ister.
Private Function NewFxTable() As Variant
    NewFxTable = Array("IFS|2019", "SWITCH|2019", "MAXIFS|2019", "MINIFS|2019", "CONCAT|2019", "TEXTJOIN|2019", _
        "XLOOKUP|2021", "XMATCH|2021", "FILTER|2021", "UNIQUE|2021", "SORT|2021", "SORTBY|2021", "SEQUENCE|2021", "RANDARRAY|2021", "LET|2021", _
        "LAMBDA|2024", "MAP|2024", "REDUCE|2024", "SCAN|2024", "MAKEARRAY|2024", "BYROW|2024", "BYCOL|2024", "ISOMITTED|2024", _
        "TEXTSPLIT|2024", "TEXTBEFORE|2024", "TEXTAFTER|2024", "VSTACK|2024", "HSTACK|2024", "TAKE|2024", "DROP|2024", "CHOOSECOLS|2024", "CHOOSEROWS|2024", _
        "TOCOL|2024", "TOROW|2024", "WRAPROWS|2024", "WRAPCOLS|2024", "EXPAND|2024", "IMAGE|2024", "VALUETOTEXT|2024", "ARRAYTOTEXT|2024", _
        "REGEXTEST|365", "REGEXEXTRACT|365", "REGEXREPLACE|365", "GROUPBY|365", "PIVOTBY|365", "PERCENTOF|365", "TRIMRANGE|365", "TRANSLATE|365", "DETECTLANGUAGE|365", "COPILOT|365", "PY|365")
End Function

Private Function VerRank(ByVal v As String) As Long
    Select Case v
        Case "2019": VerRank = 1
        Case "2021": VerRank = 2
        Case "2024": VerRank = 3
        Case "365": VerRank = 4
    End Select
End Function

' Formüldeki yeni fonksiyonlar: "2021:FILTER,UNIQUE" gibi; en yüksek sürüm minVer'e
Public Function NewFxIn(ByVal f As String, ByRef minVer As String) As String
    Dim t As Variant, i As Long, p As Variant, u As String, k As Long, ch As String, found As String, ok As Boolean
    minVer = ""
    u = UCase$(f)
    u = Replace(u, "_XLFN._XLWS.", "")
    u = Replace(u, "_XLFN.", "")
    u = Replace(u, "_XLPM.", "")
    t = NewFxTable()
    For i = 0 To UBound(t)
        p = Split(t(i), "|")
        k = InStr(u, p(0) & "(")
        Do While k > 0
            ok = True
            If k > 1 Then
                ch = Mid$(u, k - 1, 1)
                If (ch >= "A" And ch <= "Z") Or (ch >= "0" And ch <= "9") Or ch = "." Or ch = "_" Then ok = False
            End If
            If ok Then
                found = found & p(0) & ","
                If VerRank(p(1)) > VerRank(minVer) Then minVer = p(1)
                Exit Do
            End If
            k = InStr(k + 1, u, p(0) & "(")
        Loop
    Next i
    If InStr(u, "OTO.") > 0 Then
        found = found & "OTO. paketi,"
        If VerRank("2024") > VerRank(minVer) Then minVer = "2024"
    End If
    If Len(found) > 0 Then NewFxIn = Left$(found, Len(found) - 1)
End Function

Private Function CellSpills(ByVal c As Object) As Boolean
    On Error Resume Next
    CellSpills = c.HasSpill
    Err.Clear
End Function

Public Sub X_EskiExcelDenetimi()
    Dim wb As Object, ws As Object, rep As Object, rng As Object, c As Object, f As String, fx As String, mv As String, r As Long, nA As Long, nm As Object, s As String, total As Long, q As Variant, one As String
    Dim cnt(1 To 4) As Long
    Dim addrs() As String
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    ReDim addrs(1 To 100)
    For Each ws In wb.Worksheets
        If ws.Name <> "Eski Excel denetimi" Then
            Set rng = Nothing
            On Error Resume Next
            Set rng = ws.UsedRange.SpecialCells(-4123)
            Err.Clear
            On Error GoTo Fail
            If Not rng Is Nothing Then
                For Each c In rng.Cells
                    f = c.Formula
                    fx = NewFxIn(f, mv)
                    If Len(fx) = 0 Then
                        If CellSpills(c) Then
                            fx = "taşan dizi"
                            mv = "2021"
                        End If
                    End If
                    If Len(fx) > 0 Then
                        nA = nA + 1
                        If nA > UBound(addrs) Then
                            ReDim Preserve addrs(1 To nA * 2)
                        End If
                        one = "" & ws.Name & "|" & c.Address(False, False) & "|" & mv & "|" & fx & "|" & f
                        addrs(nA) = one
                        cnt(VerRank(mv)) = cnt(VerRank(mv)) + 1
                    End If
                    If nA >= 5000 Then Exit For
                Next c
            End If
        End If
    Next ws
    For Each nm In wb.Names
        fx = NewFxIn(nm.RefersTo, mv)
        If Len(fx) > 0 Then s = s & nm.Name & " "
    Next nm
    If nA = 0 Then
        Say "Bu kitapta eski Excel'de çalışmayacak formül yok." & IIf(Len(s) > 0, vbCrLf & "Yalnız şu adlar yeni fonksiyon içeriyor (kullanılmıyorsa sorun yok): " & Trim$(s), "")
        Exit Sub
    End If
    Set rep = NewReport("Eski Excel denetimi")
    rep.Range("A1:E1").Value = Array("Sayfa", "Hücre", "En az gereken Excel", "Yeni fonksiyonlar", "Formül")
    rep.Range("A1:E1").Font.Bold = True
    For r = 1 To nA
        q = Split(addrs(r), "|", 5)
        rep.Cells(r + 1, 1).Value = "'" & q(0)
        rep.Cells(r + 1, 2).Value = "'" & q(1)
        rep.Hyperlinks.Add Anchor:=rep.Cells(r + 1, 2), Address:="", SubAddress:="'" & Replace(q(0), "'", "''") & "'!" & q(1), TextToDisplay:=q(1)
        rep.Cells(r + 1, 3).Value = "'" & IIf(q(2) = "365", "Microsoft 365", "Excel " & q(2))
        rep.Cells(r + 1, 4).Value = "'" & q(3)
        rep.Cells(r + 1, 5).Value = "'" & q(4)
    Next r
    rep.Columns("A:D").AutoFit
    rep.Columns("E").ColumnWidth = 70
    total = nA
    s = total & " hücre yeni Excel fonksiyonu kullanıyor:" & vbCrLf & _
        "  Excel 2016 ve öncesinde bozulur: " & total & vbCrLf & _
        "  Excel 2019'da bozulur: " & (total - cnt(1)) & vbCrLf & _
        "  Excel 2021'de bozulur: " & (cnt(3) + cnt(4)) & vbCrLf & _
        "  Excel 2024'te bozulur: " & cnt(4) & vbCrLf & vbCrLf & _
        "Liste 'Eski Excel denetimi' sayfasında." & vbCrLf & vbCrLf & _
        "Eski Excel için bu hücreleri değere çevrilmiş bir kopya oluşturayım mı? Asıl dosyan değişmez."
    If AskYesUI(s) Then OldExcelCopy wb, addrs, nA
    Exit Sub
Fail:
    Oops
End Sub

Private Sub OldExcelCopy(ByVal wb As Object, ByRef addrs() As String, ByVal nA As Long)
    Dim fold As String, bnm As String, fext As String, tmpPath As String, outPath As String, cpy As Object, i As Long, qq As Variant, cl As Object, spr As Object, vv As Variant, nmo As Object, mv As String, kk As Long, drp As String
    fold = wb.Path
    If Len(fold) = 0 Then fold = Application.DefaultFilePath
    bnm = wb.Name
    kk = InStrRev(bnm, ".")
    If kk > 0 Then
        fext = Mid$(bnm, kk)
        bnm = Left$(bnm, kk - 1)
    Else
        fext = ".xlsx"
    End If
    tmpPath = TempFolder() & "otopano_kopya" & Format$(Now, "hhmmss") & fext
    outPath = fold & Application.PathSeparator & bnm & " (eski Excel).xlsx"
    wb.SaveCopyAs tmpPath
    Set cpy = Application.Workbooks.Open(tmpPath, False)
    For i = 1 To nA
        qq = Split(addrs(i), "|", 5)
        Set cl = cpy.Worksheets(CStr(qq(0))).Range(CStr(qq(1)))
        If CellSpills(cl) Then
            Set spr = cl.SpillingToRange
            vv = spr.Value
            spr.Value = KeepText(vv)
        Else
            cl.Value = KeepText(cl.Value)
        End If
    Next i
    For i = cpy.Names.Count To 1 Step -1
        Set nmo = cpy.Names(i)
        If Len(NewFxIn(nmo.RefersTo, mv)) > 0 Then
            drp = drp & nmo.Name & " "
            nmo.Delete
        End If
    Next i
    Application.DisplayAlerts = False
    On Error Resume Next
    cpy.Worksheets("Eski Excel denetimi").Delete
    Err.Clear
    On Error GoTo 0
    cpy.SaveAs Filename:=outPath, FileFormat:=51
    Application.DisplayAlerts = True
    cpy.Close False
    On Error Resume Next
    Kill tmpPath
    On Error GoTo 0
    Say "Eski Excel kopyası hazır: " & outPath & vbCrLf & vbCrLf & nA & " hücre değere çevrildi; bu hücreler artık kendiliğinden güncellenmez." & IIf(Len(drp) > 0, vbCrLf & "Silinen adlar: " & Trim$(drp), "")
End Sub
