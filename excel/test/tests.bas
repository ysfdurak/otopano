
Private mOut As Integer
Private Sub W(ByVal k As String, ByVal v As Variant)
    Dim s As String
    If IsEmpty(v) Then
        s = "<empty>"
    Else
        s = CStr(v)
    End If
    Print #mOut, k & " => " & s
End Sub
Private Function Sheet2D(ByVal idx As Long) As Variant
    Dim sh As Object, cur As Object, d As Variant, r As Long, c As Long, a() As Variant, nR As Long, nC As Long
    sh = ThisComponent.Sheets.getByIndex(idx)
    cur = sh.createCursor()
    cur.gotoEndOfUsedArea(False)
    nR = cur.RangeAddress.EndRow + 1
    nC = cur.RangeAddress.EndColumn + 1
    d = sh.getCellRangeByPosition(0, 0, nC - 1, nR - 1).getDataArray()
    ReDim a(1 To nR, 1 To nC)
    For r = 1 To nR
        For c = 1 To nC
            If d(r - 1)(c - 1) = "" Then
                a(r, c) = Empty
            Else
                a(r, c) = d(r - 1)(c - 1)
            End If
        Next c
    Next r
    Sheet2D = a
End Function
Public Sub RunTests(ByVal outPath As String)
    mOut = FreeFile
    Open outPath For Output As #mOut
    W "tx", TX("Dosya seç")
    W "fold1", Fold("  İSTANBUL  ve   Şişli ")
    W "fold2", Fold("Çığ ÖĞÜ")
    W "miss1", IsMissingToken("N/A")
    W "miss2", IsMissingToken("Ankara")
    W "miss3", IsMissingToken("#YOK")
    Dim cases As Variant, i As Long
    cases = Array("1.234,56 ₺", "1,234.56", "12,5", "12.5", "1.234", "12,500", "1.234.567", "(1.000,50)", "%12", "12%", "₺ 7,5", "1234-", "abc", "12a", "00123", "1,2,3", "2024-01-05")
    For i = 0 To UBound(cases)
        W "num " & cases(i), LooksNumeric(CStr(cases(i))) & "|" & DecimalVote(CStr(cases(i))) & "|" & ParseNum(CStr(cases(i)), ",") & "|" & ParseNum(CStr(cases(i)), ".")
    Next i
    cases = Array("05.03.2024", "2024-03-05", "2024/3/5", "5/3/24", "13.03.2024", "31.02.2024", "12 Ocak 2024", "Ocak 2024", "Jan 2024", "March 5, 2024", "2024-03", "2024-03-05T10:20:00", "05.03.2024 14:30", "hello", "1.234", "12")
    For i = 0 To UBound(cases)
        W "date " & cases(i), ParseDateText(CStr(cases(i)), "dmy")
    Next i
    W "mdy", ParseDateText("3/25/2024", "mdy")
    W "period m", PeriodLabel(CDbl(DateSerial(2024, 3, 5)), "month")
    W "period q", PeriodLabel(CDbl(DateSerial(2024, 11, 5)), "quarter")
    W "grain", GrainFor(45000, 45030) & GrainFor(45000, 45500) & GrainFor(45000, 47000) & GrainFor(45000, 49000)
    W "cond1", CondHolds("Marmara", K_CAT, "esittir", "marmara;Ege", Empty)
    W "cond2", CondHolds("Akdeniz", K_CAT, "esittir", "marmara;Ege", Empty)
    W "cond3", CondHolds(CDbl(150), K_NUM, "buyuktur", 100, Empty)
    W "cond4", CondHolds(CDbl(50), K_NUM, "arasinda", 10, "60")
    W "cond5", CondHolds(Empty, K_NUM, "buyuktur", 10, Empty)
    W "cond6", CondHolds(Empty, K_CAT, "esit degil", "x", Empty)
    W "cond7", CondHolds(CDbl(DateSerial(2024, 3, 5)), K_DATE, "buyuktur", "01.03.2024", Empty)
    W "cond8", CondHolds("Yeni Ürünler", K_CAT, "icerir", "ÜRÜN", Empty)

    ' Entegrasyon: iki kaynak, ikincisinde sütun sırası farklı ve başlık 3. satırda
    Dim srcs(1 To 2) As Variant, hdrs(1 To 2) As Variant, files(1 To 2) As Variant, shs(1 To 2) As Variant
    srcs(1) = Sheet2D(0)
    srcs(2) = Sheet2D(1)
    hdrs(1) = FindHeaderRow(srcs(1))
    hdrs(2) = FindHeaderRow(srcs(2))
    W "hdr1", hdrs(1)
    W "hdr2", hdrs(2)
    files(1) = "a.csv"
    files(2) = "b.csv"
    shs(1) = "S1"
    shs(2) = "S2"
    Dim outData As Variant, names() As String, nRows As Long, nCols As Long, sr() As Long, st() As Long
    CombineSources srcs, hdrs, files, shs, 2, True, outData, names, nRows, nCols, sr, st
    W "rows", nRows
    W "cols", nCols
    W "read1", sr(1)
    W "read2", sr(2)
    W "tot", st(1) + st(2)
    Dim infos() As ColInfo, vc As Long, vd As Long, c As Long, r As Long
    ReDim infos(1 To nCols)
    GroupVotes outData, nRows, nCols, vc, vd
    W "votes", vc & "/" & vd
    For c = 1 To nCols
        infos(c).Nm = names(c)
        ConvertColumn outData, c, nRows, infos(c), vc, vd, True, 0
        W "col " & names(c), KindName(infos(c).Kind) & "|sum=" & infos(c).AggSum & "|miss=" & infos(c).Missing & "|inv=" & infos(c).Invalid & "|u=" & infos(c).Uniq & "|unit=" & infos(c).Unit & "|merged=" & infos(c).MergedKeys
    Next c
    Dim cT As Long, cS As Long, cO As Long, cD As Long
    For c = 1 To nCols
        If Fold(names(c)) = "tutar" Then cT = c
        If Fold(names(c)) = "sehir" Then cS = c
        If Fold(names(c)) = "oran" Then cO = c
        If Fold(names(c)) = "tarih" Then cD = c
    Next c
    Dim sumT As Double, sumI As Double, sumO As Double, nO As Long, sumFilt As Double, nFilt As Long, seen As Object, nDup As Long, k As String
    Set seen = NewMap()
    For r = 1 To nRows
        If Not IsEmpty(outData(r, cT)) Then
            sumT = sumT + outData(r, cT)
            If outData(r, cS) = "İstanbul" Then sumI = sumI + outData(r, cT)
        End If
        If Not IsEmpty(outData(r, cO)) Then
            sumO = sumO + outData(r, cO)
            nO = nO + 1
        End If
        If CondHolds(outData(r, cS), infos(cS).Kind, "esittir", "Bursa", Empty) And CondHolds(outData(r, cT), infos(cT).Kind, "buyuktur", 1000, Empty) Then
            nFilt = nFilt + 1
            sumFilt = sumFilt + outData(r, cT)
        End If
        k = RowKey(outData, r, nCols)
        If MapGet(seen, k) > 0 Then
            nDup = nDup + 1
        Else
            MapSet seen, k, 1
        End If
    Next r
    W "sumT", Format(sumT, "0.00")
    W "sumI", Format(sumI, "0.00")
    W "meanO", Format(sumO / nO, "0.000000")
    W "filtN", nFilt
    W "filtS", Format(sumFilt, "0.00")
    W "dups", nDup
    W "dateMin", DateIso(infos(cD).MinV)
    W "dateMax", DateIso(infos(cD).MaxV)
    W "src1", outData(1, nCols + 1)
    W "srcN", outData(nRows, nCols + 1)
    W "sample", DateIso(CDbl(outData(1, cD))) & "|" & outData(1, cS)
    Close #mOut
End Sub
