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
