Private Function ReadCellRef(ByVal ws As Object, ByVal rowN As Long) As Object
    Set ReadCellRef = ActiveWorkbook.Worksheets(CStr(ws.Cells(rowN, 3).Value)).Range(CStr(ws.Cells(rowN, 4).Value))
End Function
Private Function BookOf(ByVal sh As Object) As Object
    Set BookOf = ActiveWorkbook
End Function
Private Function LogBookName(ByVal cellX As Object) As String
    LogBookName = "x"
End Function
Private Function LogCell(ByVal ws As Object, ByVal rowN As Long) As Object
    Set LogCell = ActiveWorkbook.Worksheets(CStr(ws.Cells(rowN, 2).Value)).Range(CStr(ws.Cells(rowN, 3).Value))
End Function
Private Function LastRow(ByVal ws As Object, ByVal c As Long) As Long
    Dim r As Long
    r = 1
    Do While Len(CStr(ws.Cells(r + 1, c).Formula)) > 0
        r = r + 1
    Loop
    LastRow = r
End Function
' Gerçek Excel'in yazma davranışı (LibreOffice hoş görür): sayı biçimli hücreye yazılan rakamlı metin sayıya, Metin biçimli hücreye yazılan
' sayı metne döner; başında kesme işareti olan yazı metin kalır. Geri alma önce biçimi doğru kurmazsa sınama kırmızı olur.
Private Sub PutCell(ByVal cellX As Object, ByVal v As Variant, ByVal asFormula As Boolean)
    Dim fmt As String
    fmt = CStr(cellX.NumberFormat)
    If VarType(v) = vbString Then
        If Left$(v, 1) = "'" Then
            cellX.NumberFormat = "@"
            cellX.Value = Mid$(v, 2)
            cellX.NumberFormat = fmt
        ElseIf fmt <> "@" And Len(v) > 0 And IsNumeric(v) Then
            cellX.Value = Val(v)
        ElseIf asFormula Then
            cellX.Formula = v
        Else
            cellX.Value = v
        End If
    ElseIf fmt = "@" Then
        cellX.Value = Trim$(Str$(v))
    Else
        cellX.Value = v
    End If
End Sub
Private Sub Dok(ByVal et As String, ByVal ws As Object, ByVal nK As Long, ByVal nL As Long)
    Dim r As Long, c As Long, t As String, v As Variant
    For c = 1 To 2
        For r = 2 To IIf(c = 1, nK, nL)
            v = ws.Cells(r, c).Value
            t = "n"
            If VarType(v) = vbString Then t = "s"
            If VarType(v) = vbDate Then t = "d"
            If t = "s" Then v = CStr(v) Else v = Trim$(Str$(CDbl(v)))
            Print #1, et & "|" & IIf(c = 1, "A", "B") & "|" & t & "|" & v & "|" & ws.Cells(r, c).NumberFormat
        Next r
    Next c
End Sub
' M sayfaları (karisik.json): kesin düzeltme, sonra Ctrl+Z; her aşamada tür, değer ve biçim yazdırılır
Public Sub RunKarisik(ByVal outPath As String)
    Dim ws As Object, lg As Object, k As Long, r As Long, nK As Long, nL As Long, names As String, p As Variant, r0 As Long
    Open outPath For Output As #1
    On Error GoTo Bad
    For k = 1 To ActiveWorkbook.Worksheets.Count
        If Left$(ActiveWorkbook.Worksheets(k).Name, 1) = "M" Then names = names & ActiveWorkbook.Worksheets(k).Name & "|"
    Next k
    p = Split(names, "|")
    r0 = 1
    For k = 0 To UBound(p) - 1
        Set ws = ActiveWorkbook.Worksheets(CStr(p(k)))
        nK = LastRow(ws, 1)
        nL = LastRow(ws, 2)
        Print #1, "DURUM|" & ws.Name
        Dok "ONCE", ws, nK, nL
        QSet "1"
        MismatchFlow ws.Range(ws.Cells(2, 1), ws.Cells(nK, 1)), ws.Range(ws.Cells(2, 2), ws.Cells(nL, 2)), ""
        Dok "SONRA", ws, nK, nL
        If k Mod 2 = 0 Then
            Otoformul_GeriAl
        Else
            QSet "1"
            F_EslesmeGeriAl
        End If
        Dok "GERI", ws, nK, nL
        Set lg = ActiveWorkbook.Worksheets("Eslesme_Degisenler")
        For r = r0 + 1 To LastRow(lg, 1)
            Print #1, "LOG|" & lg.Cells(r, 3).Value & "|" & lg.Cells(r, 4).Value & "|" & lg.Cells(r, 5).Value & "|" & lg.Cells(r, 8).Value
        Next r
        r0 = LastRow(lg, 1)
    Next k
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
' Otoformül'ün geri alması (SaveUndo): karışık türlü alan bozulur, geri alınınca tür, değer, formül ve biçim aynı kalır
Public Sub RunAlan(ByVal outPath As String)
    Dim ws As Object, r As Long, rng As Object
    Open outPath For Output As #1
    On Error GoTo Bad
    Set ws = ActiveWorkbook.Worksheets("Z1")
    Dok "ONCE", ws, LastRow(ws, 1), LastRow(ws, 2)
    Print #1, "FORMUL|" & ws.Cells(2, 3).Formula & "|" & ws.Cells(2, 3).NumberFormat
    Set rng = ws.Range(ws.Cells(2, 1), ws.Cells(LastRow(ws, 1), 3))
    SaveUndo rng
    For r = 2 To LastRow(ws, 1)
        ws.Cells(r, 1).NumberFormat = "0.00"
        ws.Cells(r, 1).Value = 7
        ws.Cells(r, 2).NumberFormat = "@"
        ws.Cells(r, 2).Value = "x"
    Next r
    ws.Cells(2, 3).Value = 5
    Otoformul_GeriAl
    Dok "GERI", ws, LastRow(ws, 1), LastRow(ws, 2)
    Print #1, "FORMUL|" & ws.Cells(2, 3).Formula & "|" & ws.Cells(2, 3).NumberFormat
    Print #1, "KORU|" & KeepText("0123") & "|" & KeepText("") & "|" & VarType(KeepText(12)) & "|" & KeepText(ws.Range("A2:B3").Value)(1, 1)
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
' Her S sayfası bir durum: A sütunu anahtar, B sütunu liste (1. satır başlık)
Public Sub RunEsl(ByVal outPath As String)
    Dim ws As Object, k As Long, keys As Variant, list As Variant, items() As MisItem, n As Long, i As Long
    Open outPath For Output As #1
    On Error GoTo Bad
    For k = 1 To ActiveWorkbook.Worksheets.Count
        Set ws = ActiveWorkbook.Worksheets(k)
        If Left$(ws.Name, 1) = "S" Then
            keys = ColumnArray(ws.Range(ws.Cells(2, 1), ws.Cells(LastRow(ws, 1), 1)))
            list = ColumnArray(ws.Range(ws.Cells(2, 2), ws.Cells(LastRow(ws, 2), 2)))
            n = DiagnoseKeys(keys, list, items)
            Print #1, "DURUM|" & ws.Name & "|" & n
            For i = 1 To n
                Print #1, "ESL|" & ShowRaw(items(i).KeyRaw, items(i).KeyIsDate) & "|" & items(i).Reason & "|" & ShowRaw(items(i).ListRaw, items(i).ListIsDate) & "|" & IIf(items(i).Safe, "1", "0") & "|" & IIf(items(i).FixKey, "tablo", "liste") & "|" & items(i).Detail
            Next i
        End If
    Next k
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
' Her U sayfasında güvenli düzeltme uygulanır (AskThree = 1), sonra hücreler yazdırılır
Public Sub RunUygula(ByVal outPath As String)
    Dim ws As Object, k As Long, r As Long, nK As Long, nL As Long, names As String, p As Variant
    Open outPath For Output As #1
    On Error GoTo Bad
    For k = 1 To ActiveWorkbook.Worksheets.Count
        If Left$(ActiveWorkbook.Worksheets(k).Name, 1) = "U" Then names = names & ActiveWorkbook.Worksheets(k).Name & "|"
    Next k
    p = Split(names, "|")
    For k = 0 To UBound(p) - 1
        Set ws = ActiveWorkbook.Worksheets(CStr(p(k)))
        nK = LastRow(ws, 1)
        nL = LastRow(ws, 2)
        Print #1, "DURUM|" & ws.Name
        QSet "1"
        MismatchFlow ws.Range(ws.Cells(2, 1), ws.Cells(nK, 1)), ws.Range(ws.Cells(2, 2), ws.Cells(nL, 2)), ""
        For r = 2 To nK
            Print #1, "HUCRE|A|" & VarType(ws.Cells(r, 1).Value) & "|" & ws.Cells(r, 1).Text
            If ws.Name = "U5" Then Print #1, "BICIM|" & ws.Cells(r, 1).NumberFormat
        Next r
        For r = 2 To nL
            Print #1, "HUCRE|B|" & VarType(ws.Cells(r, 2).Value) & "|" & ws.Cells(r, 2).Text
        Next r
    Next k
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
' G sayfasında güvenli düzeltme uygulanır; sonra ilk satır tek başına, kalanlar toplu geri alınır. Bir hücre arada elle değiştirilir.
Public Sub RunGeriAl(ByVal outPath As String)
    Dim ws As Object, lg As Object, r As Long, nK As Long
    Open outPath For Output As #1
    On Error GoTo Bad
    Set ws = ActiveWorkbook.Worksheets("G1")
    nK = LastRow(ws, 1)
    QSet "1"
    MismatchFlow ws.Range(ws.Cells(2, 1), ws.Cells(nK, 1)), ws.Range(ws.Cells(2, 2), ws.Cells(LastRow(ws, 2), 2)), ""
    Set lg = ActiveWorkbook.Worksheets("Eslesme_Degisenler")
    For r = 2 To LastRow(lg, 1)
        Print #1, "LOG|" & lg.Cells(r, 2).Value & "|" & lg.Cells(r, 3).Value & "|" & lg.Cells(r, 4).Value & "|" & lg.Cells(r, 5).Value & "|" & lg.Cells(r, 6).Value & "|" & lg.Cells(r, 7).Value
    Next r
    lg.Cells(2, 7).Value = "Evet"
    lg.Activate
    F_EslesmeGeriAl
    Print #1, "TEK|" & VarType(ws.Cells(2, 1).Value) & "|" & ws.Cells(2, 1).Text & "|" & VarType(ws.Cells(3, 1).Value) & "|" & ws.Cells(3, 1).Text & "|" & lg.Cells(2, 8).Value
    ws.Cells(3, 1).Value = "ELLE"
    QSet "2"
    F_EslesmeGeriAl
    For r = 2 To nK
        Print #1, "SON|" & VarType(ws.Cells(r, 1).Value) & "|" & ws.Cells(r, 1).Text
    Next r
    For r = 2 To LastRow(lg, 1)
        Print #1, "DURUM2|" & lg.Cells(r, 8).Value
    Next r
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
' Y sayfalarında farklı yazımlar birleştirilir (tarayıcı okurken aynısını yapar), A sütunu yazdırılır
Public Sub RunYazim(ByVal outPath As String)
    Dim k As Long, r As Long, ex As String, nt As String, n As Long
    Open outPath For Output As #1
    On Error GoTo Bad
    For k = 1 To ActiveWorkbook.Worksheets.Count
        If Left$(ActiveWorkbook.Worksheets(k).Name, 1) = "Y" Then
            Set mPWs = ActiveWorkbook.Worksheets(k)
            mPFirst = 2
            mPLast = LastRow(mPWs, 1)
            mPCol1 = 1
            mPN = 2
            ReDim mPKind(1 To 2)
            ReDim mPNames(1 To 2)
            mPKind(1) = K_TEXT
            mPKind(2) = K_NUM
            mPNames(1) = "Ad"
            n = OzVarScan(True, ex, nt)
            Print #1, "NOT|" & n & "|" & Replace(nt, vbLf, " / ")
            For r = 2 To mPLast
                Print #1, "YAZ|" & mPWs.Name & "|" & mPWs.Cells(r, 1).Value
            Next r
        End If
    Next k
    Set mPWs = ActiveWorkbook.Worksheets("N1")
    For r = 2 To LastRow(mPWs, 1)
        ex = CStr(mPWs.Cells(r, 1).Value)
        nt = ""
        If LooksNumeric(ex) Then nt = Trim$(Str$(ParseNum(ex, ",")))
        Print #1, "SAYI|" & ex & "|" & nt
    Next r
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
' K sayfaları: noktalı sütunun türü ve değerleri; N2: sayı yazımları (tarayıcıyla ortak dosyalar)
Public Sub RunKod(ByVal outPath As String)
    Dim ws As Object, k As Long, r As Long, p As Variant
    Open outPath For Output As #1
    On Error GoTo Bad
    For k = 1 To ActiveWorkbook.Worksheets.Count
        Set ws = ActiveWorkbook.Worksheets(k)
        If Left$(ws.Name, 1) = "K" Then
            KodYaz ws
        ElseIf ws.Name = "N2" Then
            For r = 2 To LastRow(ws, 1)
                p = Empty
                If LooksNumeric(CStr(ws.Cells(r, 1).Value)) Then p = ParseNum(CStr(ws.Cells(r, 1).Value), ",")
                If IsEmpty(p) Then Print #1, "YZ|" Else Print #1, "YZ|" & Trim$(Str$(p))
            Next r
        ElseIf ws.Name = "N3" Then
            For r = 2 To LastRow(ws, 1)
                p = CDbl(ws.Cells(r, 1).Value)
                Print #1, "KRS|" & Abs(CondHolds(p, K_NUM, "esittir", CDbl(ws.Cells(r, 2).Value), Empty)) & Abs(CondHolds(p, K_NUM, "esit degil", CDbl(ws.Cells(r, 2).Value), Empty)) & Abs(CondHolds(p, K_NUM, "kucuktur", CDbl(ws.Cells(r, 2).Value), Empty)) & Abs(CondHolds(p, K_NUM, "buyuktur", CDbl(ws.Cells(r, 2).Value), Empty)) & Abs(CondHolds(p, K_NUM, "arasinda", CDbl(ws.Cells(r, 2).Value), CDbl(ws.Cells(r, 2).Value)))
            Next r
        End If
    Next k
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
Private Sub KodYaz(ByVal ws As Object)
    Dim r As Long, n As Long, info As ColInfo, d As Variant, vC As Long, vD As Long
    n = LastRow(ws, 1) - 1
    ReDim d(1 To n, 1 To 1)
    For r = 1 To n
        d(r, 1) = NormCell(ws.Cells(r + 1, 1).Value)
    Next r
    info.Nm = CStr(ws.Cells(1, 1).Value)
    GroupVotes d, n, 1, vC, vD
    ConvertColumn d, 1, n, info, vC, vD, False, 0
    Print #1, "KOL|" & ws.Name & "|" & KindName(info.Kind) & "|" & info.Invalid & "|" & info.BadAt & "|" & info.KodNot & "|" & IIf(info.KodSor, "1", "0")
    Print #1, "USL|" & ws.Name & "|" & IIf(RangeExp(ws.Range(ws.Cells(2, 1), ws.Cells(n + 1, 1))), "1", "0")
    For r = 1 To n
        If IsEmpty(d(r, 1)) Then
            Print #1, "DEG|" & ws.Name & "|"
        ElseIf VarType(d(r, 1)) = vbDouble Then
            Print #1, "DEG|" & ws.Name & "|" & Trim$(Str$(d(r, 1)))
        Else
            Print #1, "DEG|" & ws.Name & "|" & d(r, 1)
        End If
    Next r
End Sub
' T1: rapor açılır, ilk türün toplu onayı Evet yapılıp uygulanır
Public Sub RunToplu(ByVal outPath As String)
    Dim ws As Object, w As Object, r As Long
    Open outPath For Output As #1
    On Error GoTo Bad
    Set ws = ActiveWorkbook.Worksheets("T1")
    Set w = WriteReportOf(ws)
    r = 7
    Do While Len(CStr(w.Cells(r, 1).Value)) > 0
        Print #1, "GRP|" & w.Cells(r, 1).Value & "|" & w.Cells(r, 3).Value & "|" & w.Cells(r, 4).Value & "|" & w.Cells(r, 6).Value
        Print #1, "ACK|" & w.Cells(r, 5).Value
        r = r + 1
    Loop
    w.Cells(7, 6).Value = "Evet"
    ApplyFixes w, False
    For r = 2 To LastRow(ws, 1)
        Print #1, "TOP|" & ws.Cells(r, 1).Value
    Next r
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
Private Function WriteReportOf(ByVal ws As Object) As Object
    Dim a As Object, b As Object, keys As Variant, list As Variant, items() As MisItem, n As Long
    Set a = ws.Range(ws.Cells(2, 1), ws.Cells(LastRow(ws, 1), 1))
    Set b = ws.Range(ws.Cells(2, 2), ws.Cells(LastRow(ws, 2), 2))
    keys = ColumnArray(a)
    list = ColumnArray(b)
    n = DiagnoseKeys(keys, list, items)
    Set WriteReportOf = WriteReport(items, n, a, b, False)
End Function
