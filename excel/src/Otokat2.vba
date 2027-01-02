Attribute VB_Name = "Otokat2"
Option Explicit

Private Const VURGU_RENK As Long = 10092543
Private mSynNames As String
Private mSynVals() As String
Private mSynN As Long
Private mFoldIds As String
Private mFoldVals(1 To 20) As String

' ---------- Hızlı ve temizleme ----------

Public Sub X_GeriAl()
    Otoformul_GeriAl
End Sub

Public Sub X_OtoSigdir()
    On Error GoTo Fail
    If TypeName(Application.Selection) <> "Range" Then Exit Sub
    If Application.Selection.Cells.Count = 1 Then
        Application.ActiveSheet.UsedRange.Columns.AutoFit
    Else
        Application.Selection.Columns.AutoFit
    End If
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_TabloBicim()
    Dim rng As Object, lo As Object
    On Error GoTo Fail
    Set rng = Application.ActiveCell.CurrentRegion
    If Application.WorksheetFunction.CountA(rng) = 0 Then
        Say "Önce tablonun içinde bir hücre seç."
        Exit Sub
    End If
    If Not Application.ActiveCell.ListObject Is Nothing Then
        Say "Bu alan zaten bir tablo."
        Exit Sub
    End If
    Set lo = Application.ActiveSheet.ListObjects.Add(1, rng, , 1)
    lo.TableStyle = "TableStyleMedium2"
    rng.Columns.AutoFit
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_BosDoldur()
    Dim rng As Object, ans As String, txt As String, c As Object, n As Long, prevV As Variant, area As Object, col As Object
    On Error GoTo Fail
    Set rng = Application.Selection
    If rng.Cells.Count = 1 Then Set rng = Application.ActiveCell.CurrentRegion
    If Not AskTextUI("Boş hücreler neyle dolsun?" & vbCrLf & "1 = Üstteki değerle" & vbCrLf & "2 = Yazacağım değerle", "1", ans) Then Exit Sub
    If Trim$(ans) = "2" Then
        If Not AskTextUI("Değer?", "0", txt) Then Exit Sub
        For Each c In rng.Cells
            If Len(CStr(c.Formula)) = 0 Then
                If IsNumeric(txt) Then
                    c.Value = CDbl(txt)
                Else
                    c.Value = "'" & txt
                End If
                n = n + 1
            End If
        Next c
    Else
        For Each area In rng.Areas
            For Each col In area.Columns
                prevV = Empty
                For Each c In col.Cells
                    If Len(CStr(c.Formula)) = 0 Then
                        If Not IsEmpty(prevV) Then
                            c.Value = KeepText(prevV)
                            n = n + 1
                        End If
                    Else
                        prevV = c.Value
                    End If
                Next c
            Next col
        Next area
    End If
    Say n & " boş hücre dolduruldu."
    Exit Sub
Fail:
    Oops
End Sub

' ---------- Değer sütunu yazan araçlar ----------

Private Function ValueColumnAt(ByRef t As TableCtx, ByVal header As String) As Long
    Dim d As Long
    d = t.lastCol + 1
    Do While Application.WorksheetFunction.CountA(t.ws.Columns(d)) > 0
        d = d + 1
    Loop
    t.ws.Cells(t.hdrRow, d).Value = "'" & header
    t.ws.Cells(t.hdrRow, d).Font.Bold = True
    ValueColumnAt = d
End Function

Public Function PatternHit(ByVal s As String, ByVal pat As String) As String
    ' # rakam, ? harf, * herhangi bir karakter
    Dim i As Long, j As Long, ok As Boolean, ch As String, p As String
    For i = 1 To Len(s) - Len(pat) + 1
        ok = True
        For j = 1 To Len(pat)
            ch = Mid$(s, i + j - 1, 1)
            p = Mid$(pat, j, 1)
            If p = "#" Then
                If InStr("0123456789", ch) = 0 Then ok = False
            ElseIf p = "?" Then
                If LCase$(ch) = UCase$(ch) Then ok = False
            ElseIf p <> "*" Then
                If ch <> p Then ok = False
            End If
            If Not ok Then Exit For
        Next j
        If ok Then
            PatternHit = Mid$(s, i, Len(pat))
            Exit Function
        End If
    Next i
End Function

Public Sub X_DesenBul()
    Dim t As TableCtx, col As Long, pat As String, d As Long, r As Long, n As Long, s As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    If Not AskTextUI("Kalıp: # rakam, ? harf, * herhangi bir karakter" & vbCrLf & "Örnek: ##-??", "##-??", pat) Then Exit Sub
    If Len(pat) = 0 Then Exit Sub
    d = ValueColumnAt(t, HeaderOf(t, col) & " desen")
    For r = t.firstRow To t.lastRow
        s = PatternHit(CStr(t.ws.Cells(r, col).Text), pat)
        If Len(s) > 0 Then
            t.ws.Cells(r, d).Value = "'" & s
            n = n + 1
        End If
    Next r
    Say n & " satırda kalıp bulundu."
    Exit Sub
Fail:
    Oops
End Sub

Public Function DedupeList(ByVal s As String, ByVal sep As String) As String
    Dim p As Variant, i As Long, out As String, k As String
    p = Split(s, sep)
    For i = 0 To UBound(p)
        k = Trim$(p(i))
        If Len(k) > 0 Then
            If InStr(vbLf & out, vbLf & k & vbLf) = 0 Then out = out & k & vbLf
        End If
    Next i
    If Len(out) > 0 Then out = Left$(out, Len(out) - 1)
    DedupeList = Replace(out, vbLf, sep & " ")
End Function

Public Sub X_HucreTekrar()
    Dim t As TableCtx, col As Long, sep As String, d As Long, r As Long
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    If Not AskTextUI("Değerler hangi işaretle ayrılmış?", ",", sep) Then Exit Sub
    If Len(sep) = 0 Then Exit Sub
    d = ValueColumnAt(t, HeaderOf(t, col) & " tekrarsız")
    For r = t.firstRow To t.lastRow
        t.ws.Cells(r, d).Value = "'" & DedupeList(CStr(t.ws.Cells(r, col).Text), sep)
    Next r
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_BenzersizVurgula()
    Dim rng As Object, fc As Object
    On Error GoTo Fail
    If TypeName(Application.Selection) <> "Range" Then Exit Sub
    Set rng = Application.Selection
    If rng.Cells.Count = 1 Then Set rng = Application.ActiveCell.EntireColumn
    Set fc = rng.FormatConditions.AddUniqueValues
    fc.DupeUnique = 0
    fc.Interior.Color = RGB(198, 224, 180)
    Exit Sub
Fail:
    Oops
End Sub

' ---------- Tarih ----------

' Form penceresi olmadan: ayın takvimi soru kutusunda gösterilir, gün yazılır; < ve > ile ay değişir.
Public Sub X_TarihSec()
    Dim sel As Object, d As Date, y As Long, m As Long, s As String, ans As String, first As Date, wd As Long, k As Long, ln As String, c As Object
    Dim aylar As Variant
    On Error GoTo Fail
    If TypeName(Application.Selection) <> "Range" Then Exit Sub
    Set sel = Application.Selection
    d = Date
    If IsDate(sel.Cells(1, 1).Value) Then d = CDate(sel.Cells(1, 1).Value)
    y = Year(d)
    m = Month(d)
    aylar = LxMonths()
    Do
        first = DateSerial(y, m, 1)
        s = aylar(m - 1) & " " & y & vbCrLf & "Pt  Sa  Ça  Pe  Cu  Ct  Pz" & vbCrLf
        wd = Weekday(first, vbMonday)
        ln = String$((wd - 1) * 4, " ")
        For k = 1 To Day(DateSerial(y, m + 1, 0))
            ln = ln & Right$(" " & k, 2) & "  "
            If (wd - 1 + k) Mod 7 = 0 Then
                s = s & ln & vbCrLf
                ln = ""
            End If
        Next k
        If Len(Trim$(ln)) > 0 Then s = s & ln & vbCrLf
        s = s & vbCrLf & "Gün yaz (örnek 15). Önceki ay: <   Sonraki ay: >   Bugün: b"
        If Not AskTextUI(s, CStr(Day(d)), ans) Then Exit Sub
        ans = Trim$(ans)
        If ans = "<" Then
            m = m - 1
            If m = 0 Then
                m = 12
                y = y - 1
            End If
        ElseIf ans = ">" Then
            m = m + 1
            If m = 13 Then
                m = 1
                y = y + 1
            End If
        ElseIf LCase$(ans) = "b" Then
            d = Date
            Exit Do
        ElseIf IsDigitsOnly(ans) Then
            k = CLng(ans)
            If k >= 1 And k <= Day(DateSerial(y, m + 1, 0)) Then
                d = DateSerial(y, m, k)
                Exit Do
            End If
        End If
    Loop
    For Each c In sel.Cells
        c.Value = CDbl(d)
        c.NumberFormat = OtoDF()
    Next c
    Exit Sub
Fail:
    Oops
End Sub

Public Function ParseTrDate(ByVal s As String, ByRef d As Date) As Boolean
    Dim p As Variant, g As Long, a As Long, y As Long
    s = Replace(Replace(Trim$(s), "/", "."), "-", ".")
    p = Split(s, ".")
    If UBound(p) <> 2 Then Exit Function
    If Not IsNumeric(p(0)) Or Not IsNumeric(p(1)) Or Not IsNumeric(p(2)) Then Exit Function
    g = CLng(p(0))
    a = CLng(p(1))
    y = CLng(p(2))
    If y < 100 Then y = y + 2000
    If a < 1 Or a > 12 Or g < 1 Or g > 31 Or y < 1900 Then Exit Function
    d = DateSerial(y, a, g)
    If Day(d) <> g Then Exit Function
    ParseTrDate = True
End Function

Public Sub F_TarihKontrol()
    ColumnFormula "IF({x}="""",""Boş"",IF(ISERROR({x}),""Hatalı"",IF(ISNUMBER({x}),""Tarih"",""Tarih değil"")))", "{h} kontrol", ""
End Sub
Public Sub F_YilCeyrek()
    ColumnFormula "YEAR({x})&""-Ç""&ROUNDUP(MONTH({x})/3,0)", "{h} çeyrek etiketi", ""
End Sub
Public Sub F_AyBasi()
    ColumnFormula "{x}-DAY({x})+1", "{h} ay başı", OtoDF()
End Sub

Public Sub X_TarihHiyerarsi()
    Dim keepC As Object
    On Error GoTo Fail
    Set keepC = Application.ActiveCell
    ColumnFormula "YEAR({x})", "{h} yıl", "0"
    keepC.Select
    ColumnFormula "YEAR({x})&""-Ç""&ROUNDUP(MONTH({x})/3,0)", "{h} çeyrek", ""
    keepC.Select
    ColumnFormula "MONTH({x})", "{h} ay", "0"
    keepC.Select
    ColumnFormula "YEAR({x})&""-""&RIGHT(""0""&MONTH({x}),2)", "{h} yıl-ay", ""
    keepC.Select
    ColumnFormula "WEEKNUM({x},21)", "{h} hafta", "0"
    keepC.Select
    ColumnFormula "DAY({x})", "{h} gün", "0"
    Exit Sub
Fail:
    Oops
End Sub

' ---------- Ek formüller ----------

Public Sub F_CumleDuzeni()
    ColumnFormula "UPPER(LEFT({x},1))&LOWER(MID({x},2,LEN({x})))", "{h} cümle düzeni", ""
End Sub
Public Sub F_BasaSona()
    Dim a As String, b As String
    If Not AskText("Başa ne eklensin? (boş olabilir)", "", a) Then Exit Sub
    If Not AskText("Sona ne eklensin? (boş olabilir)", "", b) Then Exit Sub
    ColumnFormula QuoteText(a) & "&{x}&" & QuoteText(b), "{h} eklenmiş", ""
End Sub
Public Sub F_Iceriyor()
    Dim a As String
    If Not AskText("Aranan metin?", "", a) Then Exit Sub
    ColumnFormula "IF(ISNUMBER(SEARCH(" & QuoteText(a) & ",{x})),""Evet"",""Hayır"")", "{h} içeriyor mu", ""
End Sub
Public Sub F_HareketliOrt()
    Dim a As String, n As Long, t As TableCtx
    If Not AskText("Kaç satırlık ortalama?", "3", a) Then Exit Sub
    If Not IsDigitsOnly(a) Then Exit Sub
    n = CLng(a)
    If n < 2 Then Exit Sub
    If Not GetTable(t) Then Exit Sub
    ColumnFormula "IF(ROW()-" & t.firstRow & "+1<" & n & ","""",AVERAGE(INDEX({col},ROW()-" & t.firstRow & "+2-" & n & "):INDEX({col},ROW()-" & t.firstRow & "+1)))", "{h} " & n & " satır ortalaması", ""
End Sub
Public Sub F_OncekiFark()
    Dim t As TableCtx
    If Not GetTable(t) Then Exit Sub
    ColumnFormula "IF(ROW()=" & t.firstRow & ","""",{x}-INDEX({col},ROW()-" & t.firstRow & "))", "{h} fark", ""
End Sub
Public Sub F_ZPuani()
    ColumnFormula "IF(ISNUMBER({x}),({x}-AVERAGE({col}))/STDEV({col}),"""")", "{h} z puanı", "0.00"
End Sub
Public Sub F_Aykiri()
    ColumnFormula "IF(ISNUMBER({x}),IF(ABS({x}-AVERAGE({col}))>3*STDEV({col}),""Aykırı"",""Normal""),"""")", "{h} aykırı mı", ""
End Sub
Public Sub F_Olcekle()
    ColumnFormula "IF(ISNUMBER({x}),({x}-MIN({col}))/(MAX({col})-MIN({col})),"""")", "{h} ölçekli", "0.00"
End Sub
Public Sub F_YuzdelikSira()
    ColumnFormula "IF(ISNUMBER({x}),PERCENTRANK({col},{x}),"""")", "{h} yüzdelik", "0.0%"
End Sub
Public Sub F_EnBuyugeOran()
    ColumnFormula "IFERROR({x}/MAX({col}),"""")", "{h} en büyüğe oran", "0.0%"
End Sub
Public Sub F_GrupSay()
    ColumnFormula "COUNTIF({col},{x})", "{h} kayıt sayısı", "0"
End Sub
Public Sub F_AralikGrubu()
    Dim a As String, la As String
    If Not AskText("Aralık genişliği?", "10", a) Then Exit Sub
    la = NumberLiteral(a)
    If Len(la) = 0 Then Exit Sub
    ColumnFormula "IF(ISNUMBER({x}),FLOOR({x}," & la & ")&""-""&(FLOOR({x}," & la & ")+" & la & "),"""")", "{h} aralığı", ""
End Sub

Private Function TwoColStep(ByRef t As TableCtx, ByRef c1 As Long, ByRef c2 As Long, ByVal prompt As String) As Boolean
    If Not GetTable(t) Then Exit Function
    c1 = Application.ActiveCell.Column
    TwoColStep = PickSameSheet(t, prompt, c2)
End Function
Private Function SpanOf(ByRef t As TableCtx, ByVal c As Long) As String
    SpanOf = t.prefix & "$" & ColLetters(c) & "$" & t.firstRow & ":$" & ColLetters(c) & "$" & t.lastRow
End Function
Public Sub F_GrupPay()
    Dim t As TableCtx, c1 As Long, c2 As Long, h As String, target As Object
    On Error GoTo Fail
    If Not TwoColStep(t, c1, c2, "Grup sütunundan bir hücre seç.") Then Exit Sub
    h = HeaderOf(t, c1) & " " & HeaderOf(t, c2) & " içi pay"
    Finish NewColumn(t, h, "=IFERROR(" & RowRef(t, c1) & "/SUMIF(" & SpanOf(t, c2) & "," & RowRef(t, c2) & "," & SpanOf(t, c1) & "),"""")", "0.0%", target), h
    Exit Sub
Fail:
    Oops
End Sub
Public Sub F_GrupSira()
    Dim t As TableCtx, c1 As Long, c2 As Long, h As String, target As Object
    On Error GoTo Fail
    If Not TwoColStep(t, c1, c2, "Grup sütunundan bir hücre seç.") Then Exit Sub
    h = HeaderOf(t, c1) & " " & HeaderOf(t, c2) & " içi sıra"
    Finish NewColumn(t, h, "=IF(ISNUMBER(" & RowRef(t, c1) & "),COUNTIFS(" & SpanOf(t, c2) & "," & RowRef(t, c2) & "," & SpanOf(t, c1) & ","">""&" & RowRef(t, c1) & ")+1,"""")", "0", target), h
    Exit Sub
Fail:
    Oops
End Sub
Public Sub F_GrupBirikimli()
    Dim t As TableCtx, c1 As Long, c2 As Long, h As String, target As Object, a As String, b As String
    On Error GoTo Fail
    If Not TwoColStep(t, c1, c2, "Grup sütunundan bir hücre seç.") Then Exit Sub
    h = HeaderOf(t, c1) & " " & HeaderOf(t, c2) & " içi birikimli"
    a = t.prefix & "$" & ColLetters(c2) & "$" & t.firstRow & ":$" & ColLetters(c2) & t.firstRow
    b = t.prefix & "$" & ColLetters(c1) & "$" & t.firstRow & ":$" & ColLetters(c1) & t.firstRow
    Finish NewColumn(t, h, "=SUMIF(" & a & "," & RowRef(t, c2) & "," & b & ")", "", target), h
    Exit Sub
Fail:
    Oops
End Sub
Public Sub F_Oran()
    Dim t As TableCtx, c1 As Long, c2 As Long, h As String, target As Object
    On Error GoTo Fail
    If Not TwoColStep(t, c1, c2, "Bölen sütundan bir hücre seç.") Then Exit Sub
    h = HeaderOf(t, c1) & " / " & HeaderOf(t, c2)
    Finish NewColumn(t, h, "=IFERROR(" & RowRef(t, c1) & "/" & RowRef(t, c2) & ","""")", "0.0%", target), h
    Exit Sub
Fail:
    Oops
End Sub

' ---------- Birleştir, özetle, çoklu arama ----------

Private Sub StackInto(ByVal rep As Object, ByVal src As Object, ByVal tag As String, ByRef nextR As Long, ByRef hdrs() As String, ByRef nH As Long)
    Dim nC As Long, nR As Long, c As Long, r As Long, h As String, k As Long, map() As Long, v As Variant
    nC = src.Columns.Count
    nR = src.Rows.Count
    If nR < 2 Then Exit Sub
    ReDim map(1 To nC)
    For c = 1 To nC
        h = Trim$(CStr(src.Cells(1, c).Text))
        If Len(h) > 0 Then
            k = 0
            For r = 1 To nH
                If StrComp(hdrs(r), h, vbTextCompare) = 0 Then k = r
            Next r
            If k = 0 Then
                nH = nH + 1
                ReDim Preserve hdrs(1 To nH)
                hdrs(nH) = h
                k = nH
                rep.Cells(1, nH + 1).Value = "'" & h
                rep.Cells(1, nH + 1).Font.Bold = True
            End If
            map(c) = k
        End If
    Next c
    v = src.Value
    For r = 2 To nR
        rep.Cells(nextR, 1).Value = "'" & tag
        For c = 1 To nC
            If map(c) > 0 Then rep.Cells(nextR, map(c) + 1).Value = KeepText(v(r, c))
        Next c
        nextR = nextR + 1
    Next r
End Sub

Public Sub X_SayfalarBirlestir()
    Dim wb As Object, ws As Object, s As String, i As Long, ans As String, p As Variant, rep As Object, nextR As Long, hdrs() As String, nH As Long, k As Long, names() As String, n As Long, cnt As Long
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    ReDim names(1 To wb.Worksheets.Count)
    For Each ws In wb.Worksheets
        If Left$(ws.Name, 5) <> "Panom" And ws.Visible = -1 Then
            n = n + 1
            names(n) = ws.Name
            s = s & n & " = " & ws.Name & vbCrLf
        End If
    Next ws
    If Not AskTextUI("Hangi sayfalar alt alta birleşsin? (örnek: 1,2,3)" & vbCrLf & vbCrLf & s, "", ans) Then Exit Sub
    p = Split(Replace(ans, " ", ""), ",")
    Set rep = NewReport("Birleşik")
    rep.Cells(1, 1).Value = "Kaynak"
    rep.Cells(1, 1).Font.Bold = True
    nextR = 2
    Application.ScreenUpdating = False
    For i = 0 To UBound(p)
        If IsDigitsOnly(CStr(p(i))) Then
            k = CLng(p(i))
            If k >= 1 And k <= n Then
                StackInto rep, wb.Worksheets(names(k)).UsedRange, names(k), nextR, hdrs, nH
                cnt = cnt + 1
            End If
        End If
    Next i
    rep.UsedRange.Columns.AutoFit
    Application.ScreenUpdating = True
    Say cnt & " sayfa birleşti, " & (nextR - 2) & " satır. Aynı başlıklar tek sütunda toplandı."
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub

Public Sub X_TablolarBirlestir()
    Dim sel As Object, rep As Object, a As Object, nextR As Long, hdrs() As String, nH As Long, i As Long
    On Error GoTo Fail
    If TypeName(Application.Selection) <> "Range" Then Exit Sub
    Set sel = Application.Selection
    If sel.Areas.Count < 2 Then
        Say "Ctrl tuşuna basılı tutarak birleştirilecek tabloları başlıklarıyla birlikte seç, sonra tekrar çalıştır."
        Exit Sub
    End If
    Set rep = NewReport("Birleşik")
    rep.Cells(1, 1).Value = "Kaynak"
    rep.Cells(1, 1).Font.Bold = True
    nextR = 2
    For Each a In sel.Areas
        i = i + 1
        StackInto rep, a, "Tablo " & i, nextR, hdrs, nH
    Next a
    rep.UsedRange.Columns.AutoFit
    Say i & " tablo birleşti, " & (nextR - 2) & " satır."
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_CokluArama()
    Dim t As TableCtx, col As Long, keyC As Object, retC As Object, sep As String, ks As Variant, rs As Variant, r As Long, i As Long, d As Long, nR As Long, joined() As String, seen As Object, idx As Long, k As String, v As String, n As Long, hits As Long
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    Set keyC = AskCellUI("Diğer listede eşleşecek sütundan bir hücre seç.")
    If keyC Is Nothing Then Exit Sub
    Set retC = AskCellUI("Getirilecek sütundan bir hücre seç.")
    If retC Is Nothing Then Exit Sub
    sep = ", "
    Dim reg As Object, r0 As Long, r1 As Long
    Set reg = keyC.CurrentRegion
    r0 = reg.Row + 1
    r1 = reg.Row + reg.Rows.Count - 1
    ks = keyC.Worksheet.Range(keyC.Worksheet.Cells(r0, keyC.Column), keyC.Worksheet.Cells(r1, keyC.Column)).Value
    rs = retC.Worksheet.Range(retC.Worksheet.Cells(r0, retC.Column), retC.Worksheet.Cells(r1, retC.Column)).Value
    Set seen = NewSet()
    ReDim joined(1 To r1 - r0 + 2)
    For i = 1 To r1 - r0 + 1
        If Not IsEmpty(ks(i, 1)) Then
            k = LCase$(CStr(ks(i, 1)))
            idx = IndexGet(seen, k)
            If idx = 0 Then
                n = n + 1
                idx = n
                IndexPut seen, k, idx
            End If
            If Not IsEmpty(rs(i, 1)) Then
                v = CStr(rs(i, 1))
                If InStr(sep & joined(idx) & sep, sep & v & sep) = 0 Then
                    If Len(joined(idx)) > 0 Then joined(idx) = joined(idx) & sep
                    joined(idx) = joined(idx) & v
                End If
            End If
        End If
    Next i
    d = ValueColumnAt(t, HeaderOf(t, col) & " eşleşmeler")
    For r = t.firstRow To t.lastRow
        If Not IsEmpty(t.ws.Cells(r, col).Value) Then
            idx = IndexGet(seen, LCase$(CStr(t.ws.Cells(r, col).Value)))
            If idx > 0 Then
                t.ws.Cells(r, d).Value = "'" & joined(idx)
                hits = hits + 1
            End If
        End If
    Next r
    Say hits & " satır eşleşti. Sonuç değer olarak yazıldı, kaynak değişirse yeniden çalıştır."
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_GrupOzet()
    Dim ans As String, g As String, y As String, ws As Object, names() As String, vals() As Double, n As Long, i As Long, c As Long, h As Long, xr As String, ag As String, nm As String, a As String
    On Error GoTo Fail
    If Not ProfileActive() Then Exit Sub
    If Not PickCol(K_CAT, "Hangi sütuna göre gruplansın?", False, "", g) Then Exit Sub
    If Not AskTextUI("Hesap? 1 = Toplam, 2 = Ortalama", "1", ans) Then Exit Sub
    ag = IIf(Trim$(ans) = "2", "mean", "sum")
    n = TopCats(g, "", "count", 5000, names, vals)
    xr = SrcByName(g)
    Set ws = NewReport(g & " özeti")
    ws.Cells(1, 1).Value = "'" & g
    ws.Cells(1, 2).Value = "Kayıt"
    h = 2
    For c = 1 To mPN
        If mPKind(c) = K_NUM Then
            h = h + 1
            ws.Cells(1, h).Value = "'" & AggName(ag) & " " & mPNames(c)
        End If
    Next c
    ws.Range(ws.Cells(1, 1), ws.Cells(1, h)).Font.Bold = True
    If UseModern("dyn") Then
        ' Excel 2021+: grup listesi de canlı; veride yeni grup çıkınca kendiliğinden eklenir
        ws.Cells(2, 1).Formula2 = "=SORT(UNIQUE(FILTER(" & xr & "," & xr & "<>"""")))"
        ws.Cells(2, 2).Formula2 = "=" & ValF("", "count", xr & ",A2#")
        h = 2
        For c = 1 To mPN
            If mPKind(c) = K_NUM Then
                h = h + 1
                ws.Cells(2, h).Formula2 = "=" & ValF(SrcRef(c), ag, xr & ",A2#")
                ws.Range(ws.Cells(2, h), ws.Cells(5002, h)).NumberFormat = "#,##0.##"
            End If
        Next c
        ws.UsedRange.Columns.AutoFit
        Exit Sub
    End If
    For i = 1 To n
        ws.Cells(i + 1, 1).Value = "'" & names(i)
        a = ws.Cells(i + 1, 1).Address(False, True)
        ws.Cells(i + 1, 2).Formula = "=" & ValF("", "count", CatCrit(xr, a))
        h = 2
        For c = 1 To mPN
            If mPKind(c) = K_NUM Then
                h = h + 1
                ws.Cells(i + 1, h).Formula = "=" & ValF(SrcRef(c), ag, CatCrit(xr, a))
                ws.Cells(i + 1, h).NumberFormat = "#,##0.##"
            End If
        Next c
    Next i
    TamFix ws.UsedRange
    ws.UsedRange.Columns.AutoFit
    Exit Sub
Fail:
    Oops
End Sub

' ---------- Resimli doğrulama ----------

Public Sub X_ResimliDogrulama()
    Dim listC As Object, target As Object, reg As Object, ws As Object, r0 As Long, r1 As Long, nmL As String, nmP As String, listRef As String, picRef As String, pic As Object, wb As Object, shp As Object, srcC As Object, stamp As String
    On Error GoTo Fail
    Set target = Application.ActiveCell
    Set listC = AskCellUI("Seçenek adlarının olduğu sütundan bir hücre seç. Resimler hemen sağındaki hücrelerin üstünde durmalı.")
    If listC Is Nothing Then Exit Sub
    Set ws = listC.Worksheet
    Set wb = ws.Parent
    Set reg = listC.CurrentRegion
    r0 = reg.Row + 1
    r1 = reg.Row + reg.Rows.Count - 1
    listRef = "='" & ws.Name & "'!" & ws.Range(ws.Cells(r0, listC.Column), ws.Cells(r1, listC.Column)).Address
    picRef = "'" & ws.Name & "'!" & ws.Range(ws.Cells(r0, listC.Column + 1), ws.Cells(r1, listC.Column + 1)).Address
    target.Validation.Delete
    target.Validation.Add Type:=3, AlertStyle:=1, Formula1:=listRef
    stamp = Format$(Now, "hhmmss")
    nmP = "OtoResim_" & stamp
    wb.Names.Add Name:=nmP, RefersTo:="=INDEX(" & picRef & ",MATCH('" & target.Worksheet.Name & "'!" & target.Address & "," & Mid$(listRef, 2) & ",0))"
    Set srcC = ws.Cells(r0, listC.Column + 1)
    srcC.Copy
    target.Worksheet.Activate
    target.Offset(0, 1).Select
    Set pic = target.Worksheet.Pictures.Paste(Link:=True)
    pic.Formula = "=" & nmP
    Application.CutCopyMode = False
    target.Select
    Say "Açılır liste ve bağlı resim eklendi. Listeden seçim yapınca resim değişir."
    Exit Sub
Fail:
    Application.CutCopyMode = False
    Oops
End Sub

' ---------- Formül denetimi: vurgulama ve liste ----------

Private Sub MarkCells(ByVal found As Object, ByVal label As String)
    If found Is Nothing Then
        Say T2("Bu sayfada " & label & " yok.", "No " & label & " on this sheet.")
    Else
        found.Interior.Color = VURGU_RENK
        Say found.Cells.Count & " " & label & " vurgulandı. Kaldırmak için Vurguları temizle komutunu kullan."
    End If
End Sub
Private Function SpecialOf(ByVal cellType As Long, ByVal valueType As Variant) As Object
    On Error Resume Next
    If IsEmpty(valueType) Then
        Set SpecialOf = Application.ActiveSheet.UsedRange.SpecialCells(cellType)
    Else
        Set SpecialOf = Application.ActiveSheet.UsedRange.SpecialCells(cellType, valueType)
    End If
    On Error GoTo 0
End Function
Public Sub X_VFormul()
    On Error GoTo Fail
    MarkCells SpecialOf(-4123, Empty), "formüllü hücre"
    Exit Sub
Fail:
    Oops
End Sub
Public Sub X_VHata()
    On Error GoTo Fail
    MarkCells SpecialOf(-4123, 16), "hatalı hücre"
    Exit Sub
Fail:
    Oops
End Sub
Public Sub X_VSabit()
    On Error GoTo Fail
    MarkCells SpecialOf(2, Empty), "sabit değerli hücre"
    Exit Sub
Fail:
    Oops
End Sub
Public Sub X_VBos()
    On Error GoTo Fail
    MarkCells SpecialOf(4, Empty), "boş hücre"
    Exit Sub
Fail:
    Oops
End Sub
Public Sub X_VDogrulama()
    On Error GoTo Fail
    MarkCells SpecialOf(-4174, Empty), "veri doğrulamalı hücre"
    Exit Sub
Fail:
    Oops
End Sub
Public Sub X_VKosullu()
    On Error GoTo Fail
    MarkCells SpecialOf(-4172, Empty), "koşullu biçimli hücre"
    Exit Sub
Fail:
    Oops
End Sub
Public Sub X_VTutarsiz()
    Dim before As Object
    On Error GoTo Fail
    X_TutarsizSec
    If TypeName(Application.Selection) = "Range" Then
        If Application.Selection.Cells.Count > 1 Then Application.Selection.Interior.Color = VURGU_RENK
    End If
    Exit Sub
Fail:
    Oops
End Sub
Public Sub X_VDisBaglanti()
    Dim fc As Object, c As Object, u As Object
    On Error GoTo Fail
    Set fc = SpecialOf(-4123, Empty)
    If Not fc Is Nothing Then
        For Each c In fc.Cells
            If InStr(c.Formula, "[") > 0 Then
                If u Is Nothing Then
                    Set u = c
                Else
                    Set u = Application.Union(u, c)
                End If
            End If
        Next c
    End If
    MarkCells u, "dış bağlantılı formül"
    Exit Sub
Fail:
    Oops
End Sub
Private Sub MarkLocked(ByVal wantLocked As Boolean, ByVal label As String)
    Dim c As Object, u As Object
    For Each c In Application.ActiveSheet.UsedRange.Cells
        If c.Locked = wantLocked Then
            If u Is Nothing Then
                Set u = c
            Else
                Set u = Application.Union(u, c)
            End If
        End If
    Next c
    MarkCells u, label
End Sub
Public Sub X_VKilitli()
    On Error GoTo Fail
    MarkLocked True, "kilitli hücre"
    Exit Sub
Fail:
    Oops
End Sub
Public Sub X_VKilitsiz()
    On Error GoTo Fail
    MarkLocked False, "kilitsiz hücre"
    Exit Sub
Fail:
    Oops
End Sub
Public Sub X_VHataSatir()
    Dim fc As Object, c As Object, u As Object, ws As Object, ur As Object, seen As String
    On Error GoTo Fail
    Set ws = Application.ActiveSheet
    Set ur = ws.UsedRange
    Set fc = SpecialOf(-4123, 16)
    If Not fc Is Nothing Then
        For Each c In fc.Cells
            If InStr(seen, "|" & c.Row & "|") = 0 Then
                seen = seen & "|" & c.Row & "|"
                If u Is Nothing Then
                    Set u = ws.Range(ws.Cells(c.Row, ur.Column), ws.Cells(c.Row, ur.Column + ur.Columns.Count - 1))
                Else
                    Set u = Application.Union(u, ws.Range(ws.Cells(c.Row, ur.Column), ws.Cells(c.Row, ur.Column + ur.Columns.Count - 1)))
                End If
            End If
        Next c
    End If
    MarkCells u, "hatalı satır hücresi"
    Exit Sub
Fail:
    Oops
End Sub
Public Sub X_VTemizle()
    Dim c As Object, n As Long
    On Error GoTo Fail
    Application.ScreenUpdating = False
    For Each c In Application.ActiveSheet.UsedRange.Cells
        If c.Interior.Color = VURGU_RENK Then
            c.Interior.Pattern = -4142
            n = n + 1
        End If
    Next c
    Application.ScreenUpdating = True
    Say n & " hücrenin vurgusu kaldırıldı."
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub
Public Sub X_GorunurSec()
    Dim f As Object
    On Error GoTo Fail
    If TypeName(Application.Selection) <> "Range" Then Exit Sub
    If Application.Selection.Cells.Count = 1 Then
        Set f = Application.ActiveCell.CurrentRegion.SpecialCells(12)
    Else
        Set f = Application.Selection.SpecialCells(12)
    End If
    f.Select
    Say f.Cells.Count & " görünür hücre seçildi."
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_FormulHaritasi()
    Dim wb As Object, ws As Object, rep As Object, r As Long, ur As Object, f As Object, nF As Long, nS As Long, nE As Long, c As Object
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Application.ScreenUpdating = False
    Set rep = NewReport("Formül haritası")
    HeaderAt rep, 1, Array("Sayfa", "Dolu hücre", "Formül", "Sabit", "Hatalı", "Formül payı")
    r = 1
    For Each ws In wb.Worksheets
        If ws.Name <> rep.Name Then
            Set f = FormulaCells(ws)
            nF = 0
            nE = 0
            If Not f Is Nothing Then
                nF = f.Cells.Count
                For Each c In f.Cells
                    If IsError(c.Value) Then nE = nE + 1
                Next c
            End If
            nS = Application.WorksheetFunction.CountA(ws.UsedRange) - nF
            r = r + 1
            rep.Cells(r, 1).Value = "'" & ws.Name
            rep.Cells(r, 2).Value = nF + nS
            rep.Cells(r, 3).Value = nF
            rep.Cells(r, 4).Value = nS
            rep.Cells(r, 5).Value = nE
            rep.Cells(r, 6).Formula = "=IFERROR(C" & r & "/B" & r & ",0)"
            rep.Cells(r, 6).NumberFormat = "0.0%"
        End If
    Next ws
    rep.Range("A:F").EntireColumn.AutoFit
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub

Public Sub X_FormulMetin()
    Dim wb As Object, ws As Object, rep As Object, r As Long, c As Object, f As Object
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Application.ScreenUpdating = False
    Set rep = NewReport("Formül metinleri")
    HeaderAt rep, 1, Array("Sayfa", "Hücre", "Formül", "Sonuç")
    r = 1
    For Each ws In wb.Worksheets
        If ws.Name <> rep.Name Then
            Set f = FormulaCells(ws)
            If Not f Is Nothing Then
                For Each c In f.Cells
                    If r < 50000 Then
                        r = r + 1
                        rep.Cells(r, 1).Value = "'" & ws.Name
                        rep.Cells(r, 2).Value = "'" & c.Address(False, False)
                        rep.Cells(r, 3).Value = "'" & c.FormulaLocal
                        rep.Cells(r, 4).Value = "'" & c.Text
                    End If
                Next c
            End If
        End If
    Next ws
    rep.Range("A:B").EntireColumn.AutoFit
    rep.Columns(3).ColumnWidth = 80
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub

Public Sub X_KopruListe()
    Dim wb As Object, ws As Object, rep As Object, r As Long, h As Object
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Set rep = NewReport("Köprüler")
    HeaderAt rep, 1, Array("Sayfa", "Hücre", "Adres", "Yazı")
    r = 1
    For Each ws In wb.Worksheets
        If ws.Name <> rep.Name Then
            For Each h In ws.Hyperlinks
                r = r + 1
                rep.Cells(r, 1).Value = "'" & ws.Name
                On Error Resume Next
                rep.Cells(r, 2).Value = "'" & h.Range.Address(False, False)
                rep.Cells(r, 3).Value = "'" & h.Address & IIf(Len(h.SubAddress) > 0, "#" & h.SubAddress, "")
                rep.Cells(r, 4).Value = "'" & h.TextToDisplay
                On Error GoTo Fail
            Next h
        End If
    Next ws
    rep.Range("A:D").EntireColumn.AutoFit
    Say (r - 1) & " köprü listelendi."
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_YorumListe()
    Dim wb As Object, ws As Object, rep As Object, r As Long, cm As Object
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Set rep = NewReport("Yorumlar")
    HeaderAt rep, 1, Array("Sayfa", "Hücre", "Tür", "Yazan", "Metin")
    r = 1
    For Each ws In wb.Worksheets
        If ws.Name <> rep.Name Then
            For Each cm In ws.Comments
                r = r + 1
                rep.Cells(r, 1).Value = "'" & ws.Name
                rep.Cells(r, 2).Value = "'" & cm.Parent.Address(False, False)
                rep.Cells(r, 3).Value = "Not"
                rep.Cells(r, 4).Value = "'" & cm.Author
                rep.Cells(r, 5).Value = "'" & cm.Text
            Next cm
            On Error Resume Next
            For Each cm In ws.CommentsThreaded
                r = r + 1
                rep.Cells(r, 1).Value = "'" & ws.Name
                rep.Cells(r, 2).Value = "'" & cm.Parent.Address(False, False)
                rep.Cells(r, 3).Value = "Yorum"
                rep.Cells(r, 4).Value = "'" & cm.Author.Name
                rep.Cells(r, 5).Value = "'" & cm.Text
            Next cm
            On Error GoTo Fail
        End If
    Next ws
    rep.Range("A:D").EntireColumn.AutoFit
    rep.Columns(5).ColumnWidth = 70
    Say (r - 1) & " yorum ve not listelendi."
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_SayfaListe()
    Dim wb As Object, ws As Object, rep As Object, r As Long
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Set rep = NewReport("Sayfalar")
    HeaderAt rep, 1, Array("Sayfa", "Durum", "Satır", "Sütun", "Korumalı", "Pivot", "Grafik")
    r = 1
    For Each ws In wb.Worksheets
        If ws.Name <> rep.Name Then
            r = r + 1
            rep.Cells(r, 1).Value = "'" & ws.Name
            rep.Cells(r, 2).Value = IIf(ws.Visible = -1, "Görünür", IIf(ws.Visible = 2, "Çok gizli", "Gizli"))
            rep.Cells(r, 3).Value = ws.UsedRange.Rows.Count
            rep.Cells(r, 4).Value = ws.UsedRange.Columns.Count
            rep.Cells(r, 5).Value = IIf(ws.ProtectContents, "Evet", "Hayır")
            rep.Cells(r, 6).Value = ws.PivotTables.Count
            rep.Cells(r, 7).Value = ws.ChartObjects.Count
        End If
    Next ws
    rep.Range("A:G").EntireColumn.AutoFit
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_KorumaOzeti()
    Dim wb As Object, ws As Object, rep As Object, r As Long
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Set rep = NewReport("Sayfa koruma")
    HeaderAt rep, 1, Array("Sayfa", "İçerik", "Nesne", "Senaryo", "Biçim izni", "Filtre izni", "Pivot izni")
    r = 1
    For Each ws In wb.Worksheets
        If ws.Name <> rep.Name Then
            r = r + 1
            rep.Cells(r, 1).Value = "'" & ws.Name
            rep.Cells(r, 2).Value = IIf(ws.ProtectContents, "Korumalı", "Açık")
            rep.Cells(r, 3).Value = IIf(ws.ProtectDrawingObjects, "Korumalı", "Açık")
            rep.Cells(r, 4).Value = IIf(ws.ProtectScenarios, "Korumalı", "Açık")
            On Error Resume Next
            rep.Cells(r, 5).Value = IIf(ws.Protection.AllowFormattingCells, "Var", "Yok")
            rep.Cells(r, 6).Value = IIf(ws.Protection.AllowFiltering, "Var", "Yok")
            rep.Cells(r, 7).Value = IIf(ws.Protection.AllowUsingPivotTables, "Var", "Yok")
            On Error GoTo Fail
        End If
    Next ws
    rep.Range("A:G").EntireColumn.AutoFit
    Exit Sub
Fail:
    Oops
End Sub

' ---------- Ek yardımcı tablolar ----------

Private Sub K2GridRows(ByVal wsH As Object, ByRef sp As GSpec, ByVal nA As Long, ByVal nB As Long)
    Dim n1() As String, n2() As String, v() As Double, a As Long, b As Long, i As Long, j As Long, xr As String, x2r As String, yr As String
    a = TopCats(sp.X, sp.Y, sp.Agg, nA, n1, v)
    b = TopCats(sp.X2, sp.Y, sp.Agg, nB, n2, v)
    xr = SrcByName(sp.X)
    x2r = SrcByName(sp.X2)
    yr = YRefOf(sp.Y)
    wsH.Cells(3, mKB).Value = "'" & sp.X
    For j = 1 To b
        wsH.Cells(3, mKB + j).Value = "'" & n2(j)
    Next j
    For i = 1 To a
        wsH.Cells(3 + i, mKB).Value = "'" & n1(i)
        For j = 1 To b
            wsH.Cells(3 + i, mKB + j).Formula = "=" & ValF(yr, sp.Agg, CatCrit(xr, wsH.Cells(3 + i, mKB).Address) & "," & CatCrit(x2r, wsH.Cells(3, mKB + j).Address))
        Next j
    Next i
    mKN = a
    mKC = b + 1
End Sub

Public Sub K2Helper2(ByVal wsH As Object, ByRef sp As GSpec)
    Dim i As Long, n As Long, a As String, names() As String, vals() As Double, xr As String, yr As String, y2r As String, ag2 As String, dr As String, c As Long
    If Len(sp.Y2) > 0 Then ag2 = IIf(mPSum(ProfileIndex(sp.Y2)), "sum", "mean")
    Select Case sp.K
        Case "dot", "bottleneck"
            K2CatRows wsH, sp, 15, False
        Case "spectrum"
            K2CatRows wsH, sp, 8, True
        Case "marimekko"
            K2GridRows wsH, sp, 8, 5
        Case "butterfly", "targetActual", "varwidth", "arrow"
            K2Hdr wsH, Array(sp.X, sp.Y, sp.Y2, "Sol")
            n = TopCats(sp.X, sp.Y, sp.Agg, 14, names, vals)
            xr = SrcByName(sp.X)
            yr = SrcByName(sp.Y)
            y2r = SrcByName(sp.Y2)
            For i = 1 To n
                wsH.Cells(3 + i, mKB).Value = "'" & names(i)
                a = wsH.Cells(3 + i, mKB).Address
                wsH.Cells(3 + i, mKB + 1).Formula = "=" & ValF(yr, sp.Agg, CatCrit(xr, a))
                wsH.Cells(3 + i, mKB + 2).Formula = "=" & ValF(y2r, ag2, CatCrit(xr, a))
                wsH.Cells(3 + i, mKB + 3).Formula = "=-ABS(" & CellA(wsH, 3 + i, mKB + 2) & ")"
            Next i
            mKN = n
        Case "deltaWf"
            K2DeltaRows wsH, sp
        Case "ring", "thermo", "kpiRing", "kpiGauge"
            K2Hdr wsH, Array("Ölçü", "Değer")
            wsH.Cells(4, mKB).Value = "'" & sp.Y
            wsH.Cells(4, mKB + 1).Formula = "=" & TotF(sp.Y, sp.Agg)
            wsH.Cells(5, mKB).Value = "'" & sp.Y2
            wsH.Cells(5, mKB + 1).Formula = "=" & TotF(sp.Y2, ag2)
            wsH.Cells(6, mKB).Value = "Oran"
            wsH.Cells(6, mKB + 1).Formula = "=IFERROR(" & CellA(wsH, 4, mKB + 1) & "/" & CellA(wsH, 5, mKB + 1) & ",0)"
            wsH.Cells(7, mKB).Value = "Dolu"
            wsH.Cells(7, mKB + 1).Formula = "=MAX(0,MIN(" & CellA(wsH, 6, mKB + 1) & ",1))"
            wsH.Cells(8, mKB).Value = "Kalan"
            wsH.Cells(8, mKB + 1).Formula = "=1-" & CellA(wsH, 7, mKB + 1)
            mKN = 5
        Case "stepDelta"
            K2Hdr wsH, Array("Dönem", ValueCaption(sp), "Önceki")
            K2TimeRows wsH, sp
            For i = 1 To mKN
                wsH.Cells(3 + i, mKB + 2).Formula = "=" & CellA(wsH, IIf(i = 1, 4, 2 + i), mKB + 1)
            Next i
        Case "forecast"
            K2ForecastRows wsH, sp
        Case "control"
            K2Hdr wsH, Array("Dönem", ValueCaption(sp), "Ortalama", "Üst sınır", "Alt sınır")
            K2TimeRows wsH, sp
            a = wsH.Range(wsH.Cells(4, mKB + 1), wsH.Cells(3 + mKN, mKB + 1)).Address
            For i = 1 To mKN
                wsH.Cells(3 + i, mKB + 2).Formula = "=AVERAGE(" & a & ")"
                wsH.Cells(3 + i, mKB + 3).Formula = "=AVERAGE(" & a & ")+3*STDEV(" & a & ")"
                wsH.Cells(3 + i, mKB + 4).Formula = "=AVERAGE(" & a & ")-3*STDEV(" & a & ")"
            Next i
        Case "roll12"
            K2Hdr wsH, Array("Dönem", ValueCaption(sp), "12 dönem toplamı")
            K2TimeRows wsH, sp
            For i = 12 To mKN
                wsH.Cells(3 + i, mKB + 2).Formula = "=SUM(" & RangeA(wsH, i - 8, mKB + 1, 3 + i, mKB + 1) & ")"
            Next i
        Case "bump"
            K2BumpRows wsH, sp
        Case "gantt"
            K2GanttRows wsH, sp
        Case "milestone"
            K2MilestoneRows wsH, sp
        Case "density"
            K2DensityRows wsH, sp
        Case "ecdf"
            K2EcdfRows wsH, sp
        Case "regScatter"
            K2ScatterRows wsH, sp
        Case "genAge"
            K2GenAgeRows wsH, sp
    End Select
End Sub

Private Sub K2DeltaRows(ByVal wsH As Object, ByRef sp As GSpec)
    Dim names() As String, vals() As Double, n As Long, i As Long, xr As String, yr As String, y2r As String, ag2 As String, a As String, cnt As Long
    ag2 = IIf(mPSum(ProfileIndex(sp.Y2)), "sum", "mean")
    n = TopCats(sp.X, sp.Y, sp.Agg, 10, names, vals)
    xr = SrcByName(sp.X)
    yr = SrcByName(sp.Y)
    y2r = SrcByName(sp.Y2)
    K2Hdr wsH, Array(sp.X, "Değer", "Taban", "Artış", "Azalış", "Birikimli")
    wsH.Cells(4, mKB).Value = "'" & sp.Y2
    wsH.Cells(4, mKB + 1).Formula = "=" & TotF(sp.Y2, ag2)
    wsH.Cells(4, mKB + 2).Value = 0
    wsH.Cells(4, mKB + 3).Formula = "=" & CellA(wsH, 4, mKB + 1)
    wsH.Cells(4, mKB + 4).Value = 0
    wsH.Cells(4, mKB + 5).Formula = "=" & CellA(wsH, 4, mKB + 1)
    For i = 1 To n
        wsH.Cells(4 + i, mKB).Value = "'" & names(i)
        a = wsH.Cells(4 + i, mKB).Address
        wsH.Cells(4 + i, mKB + 1).Formula = "=" & ValF(yr, sp.Agg, CatCrit(xr, a)) & "-" & ValF(y2r, ag2, CatCrit(xr, a))
    Next i
    cnt = n
    If mKOther Then
        cnt = n + 1
        wsH.Cells(4 + cnt, mKB).Value = "Diğer"
        wsH.Cells(4 + cnt, mKB + 1).Formula = "=" & TotF(sp.Y, sp.Agg) & "-" & TotF(sp.Y2, ag2) & "-SUM(" & RangeA(wsH, 5, mKB + 1, 3 + cnt, mKB + 1) & ")"
    End If
    For i = 1 To cnt
        wsH.Cells(4 + i, mKB + 5).Formula = "=" & CellA(wsH, 3 + i, mKB + 5) & "+" & CellA(wsH, 4 + i, mKB + 1)
        wsH.Cells(4 + i, mKB + 2).Formula = "=MIN(" & CellA(wsH, 3 + i, mKB + 5) & "," & CellA(wsH, 4 + i, mKB + 5) & ")"
        wsH.Cells(4 + i, mKB + 3).Formula = "=MAX(" & CellA(wsH, 4 + i, mKB + 1) & ",0)"
        wsH.Cells(4 + i, mKB + 4).Formula = "=MAX(-" & CellA(wsH, 4 + i, mKB + 1) & ",0)"
    Next i
    wsH.Cells(5 + cnt, mKB).Value = "'" & sp.Y
    wsH.Cells(5 + cnt, mKB + 1).Formula = "=" & TotF(sp.Y, sp.Agg)
    wsH.Cells(5 + cnt, mKB + 2).Value = 0
    wsH.Cells(5 + cnt, mKB + 3).Formula = "=" & CellA(wsH, 5 + cnt, mKB + 1)
    wsH.Cells(5 + cnt, mKB + 4).Value = 0
    wsH.Cells(5 + cnt, mKB + 5).Formula = "=" & CellA(wsH, 5 + cnt, mKB + 1)
    mKN = cnt + 2
End Sub

Private Sub K2ForecastRows(ByVal wsH As Object, ByRef sp As GSpec)
    Dim i As Long, nA As Long, y As String, x As String, g As String, p() As Double, r As Long, w As String, idx As String
    K2Hdr wsH, Array("Dönem", ValueCaption(sp), "Tahmin", "Alt", "Üst", "Sıra")
    K2TimeRows wsH, sp
    g = PeriodStarts(sp.X, p)
    nA = mKN
    y = wsH.Range(wsH.Cells(4, mKB + 1), wsH.Cells(3 + nA, mKB + 1)).Address
    x = wsH.Range(wsH.Cells(4, mKB + 5), wsH.Cells(3 + nA, mKB + 5)).Address
    For i = 1 To nA + 6
        r = 3 + i
        wsH.Cells(r, mKB + 5).Value = i
        If i > nA Then
            wsH.Cells(r, mKB).Formula = "=" & NextEdge(CellA(wsH, r - 1, mKB), g)
            wsH.Cells(r, mKB).NumberFormat = wsH.Cells(4, mKB).NumberFormat
            idx = CellA(wsH, r, mKB + 5)
            wsH.Cells(r, mKB + 2).Formula = "=INTERCEPT(" & y & "," & x & ")+SLOPE(" & y & "," & x & ")*" & idx
            w = "1.96*STEYX(" & y & "," & x & ")*SQRT(1+1/COUNT(" & x & ")+(" & idx & "-AVERAGE(" & x & "))^2/DEVSQ(" & x & "))"
            wsH.Cells(r, mKB + 3).Formula = "=" & CellA(wsH, r, mKB + 2) & "-" & w
            wsH.Cells(r, mKB + 4).Formula = "=" & CellA(wsH, r, mKB + 2) & "+" & w
        End If
    Next i
    mKN = nA + 6
End Sub

Private Sub K2BumpRows(ByVal wsH As Object, ByRef sp As GSpec)
    Dim n2() As String, v() As Double, b As Long, j As Long, i As Long, p() As Double, g As String, st As Long, n As Long, dr As String, x2r As String, yr As String, h As String, cOff As Long, a As String
    b = TopCats(sp.X2, sp.Y, sp.Agg, 6, n2, v)
    g = PeriodStarts(sp.X, p)
    n = UBound(p)
    st = 1
    If n > 12 Then st = n - 11
    n = n - st + 1
    dr = SrcByName(sp.X)
    x2r = SrcByName(sp.X2)
    yr = YRefOf(sp.Y)
    cOff = b + 2
    wsH.Cells(3, mKB).Value = "Dönem"
    For j = 1 To b
        wsH.Cells(3, mKB + j).Value = "'" & n2(j)
        wsH.Cells(3, mKB + cOff + j - 1).Value = "'" & n2(j) & " değer"
    Next j
    For i = 1 To n
        wsH.Cells(3 + i, mKB).Value = p(st + i - 1)
        wsH.Cells(3 + i, mKB).NumberFormat = IIf(g = "month", OtoAyF("mmm yy"), OtoDF())
        a = wsH.Cells(3 + i, mKB).Address
        For j = 1 To b
            wsH.Cells(3 + i, mKB + cOff + j - 1).Formula = "=" & ValF(yr, sp.Agg, CatCrit(x2r, wsH.Cells(3, mKB + j).Address) & "," & PerCrit(dr, a, NextEdge(a, g)))
        Next j
        For j = 1 To b
            wsH.Cells(3 + i, mKB + j).Formula = "=RANK(" & CellA(wsH, 3 + i, mKB + cOff + j - 1) & "," & wsH.Range(wsH.Cells(3 + i, mKB + cOff), wsH.Cells(3 + i, mKB + cOff + b - 1)).Address(False, True) & ",0)"
        Next j
    Next i
    mKN = n
    mKC = b + 1
End Sub

Private Sub K2GanttRows(ByVal wsH As Object, ByRef sp As GSpec)
    Dim xv As Variant, sv As Variant, ev As Variant, seen As Object, r As Long, n As Long, k As Long, key As String, nm() As String, s() As Double, e() As Double, i As Long, j As Long, ord() As Long, t As Long
    xv = SourceColumn(ProfileIndex(sp.X))
    sv = SourceColumn(ProfileIndex(sp.X2))
    ev = SourceColumn(ProfileIndex(sp.X3))
    Set seen = NewSet()
    ReDim nm(1 To UBound(xv, 1))
    ReDim s(1 To UBound(xv, 1))
    ReDim e(1 To UBound(xv, 1))
    For r = 1 To UBound(xv, 1)
        If Not IsEmpty(xv(r, 1)) And IsDateNum(sv(r, 1)) And IsDateNum(ev(r, 1)) Then
            key = LCase$(CStr(xv(r, 1)))
            k = IndexGet(seen, key)
            If k = 0 Then
                n = n + 1
                k = n
                IndexPut seen, key, k
                nm(k) = CStr(xv(r, 1))
                s(k) = CDbl(sv(r, 1))
                e(k) = CDbl(ev(r, 1))
            Else
                If CDbl(sv(r, 1)) < s(k) Then s(k) = CDbl(sv(r, 1))
                If CDbl(ev(r, 1)) > e(k) Then e(k) = CDbl(ev(r, 1))
            End If
        End If
    Next r
    ReDim ord(1 To IIf(n > 0, n, 1))
    For i = 1 To n
        ord(i) = i
    Next i
    For i = 2 To n
        t = ord(i)
        j = i - 1
        Do While j >= 1
            If s(ord(j)) <= s(t) Then Exit Do
            ord(j + 1) = ord(j)
            j = j - 1
        Loop
        ord(j + 1) = t
    Next i
    If n > 30 Then n = 30
    K2Hdr wsH, Array(sp.X, "Başlangıç", "Süre (gün)", "Bitiş")
    For i = 1 To n
        wsH.Cells(3 + i, mKB).Value = "'" & nm(ord(i))
        wsH.Cells(3 + i, mKB + 1).Value = s(ord(i))
        wsH.Cells(3 + i, mKB + 1).NumberFormat = "dd.mm.yy"
        wsH.Cells(3 + i, mKB + 3).Value = e(ord(i))
        wsH.Cells(3 + i, mKB + 3).NumberFormat = "dd.mm.yy"
        wsH.Cells(3 + i, mKB + 2).Formula = "=" & CellA(wsH, 3 + i, mKB + 3) & "-" & CellA(wsH, 3 + i, mKB + 1)
    Next i
    mKN = n
End Sub

Private Function IsDateNum(ByVal v As Variant) As Boolean
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        IsDateNum = True
    Else
        IsDateNum = IsNumV(v)
    End If
End Function

Private Sub K2MilestoneRows(ByVal wsH As Object, ByRef sp As GSpec)
    Dim xv As Variant, dv As Variant, seen As Object, r As Long, n As Long, k As Long, key As String, nm() As String, s() As Double, i As Long, j As Long, ta As Double, tn As String
    xv = SourceColumn(ProfileIndex(sp.X))
    dv = SourceColumn(ProfileIndex(sp.X2))
    Set seen = NewSet()
    ReDim nm(1 To UBound(xv, 1))
    ReDim s(1 To UBound(xv, 1))
    For r = 1 To UBound(xv, 1)
        If Not IsEmpty(xv(r, 1)) And IsDateNum(dv(r, 1)) Then
            key = LCase$(CStr(xv(r, 1)))
            k = IndexGet(seen, key)
            If k = 0 Then
                n = n + 1
                k = n
                IndexPut seen, key, k
                nm(k) = CStr(xv(r, 1))
                s(k) = CDbl(dv(r, 1))
            ElseIf CDbl(dv(r, 1)) < s(k) Then
                s(k) = CDbl(dv(r, 1))
            End If
        End If
    Next r
    For i = 2 To n
        ta = s(i)
        tn = nm(i)
        j = i - 1
        Do While j >= 1
            If s(j) <= ta Then Exit Do
            s(j + 1) = s(j)
            nm(j + 1) = nm(j)
            j = j - 1
        Loop
        s(j + 1) = ta
        nm(j + 1) = tn
    Next i
    If n > 14 Then n = 14
    K2Hdr wsH, Array(sp.X, "Tarih")
    For i = 1 To n
        wsH.Cells(3 + i, mKB).Value = "'" & nm(i)
        wsH.Cells(3 + i, mKB + 1).Value = s(i)
        wsH.Cells(3 + i, mKB + 1).NumberFormat = OtoDF()
    Next i
    mKN = n
End Sub

Public Function NumsOfColumn(ByVal v As Variant, ByRef out() As Double) As Long
    Dim r As Long, n As Long
    ReDim out(1 To UBound(v, 1))
    For r = 1 To UBound(v, 1)
        If IsNumV(v(r, 1)) Then
            n = n + 1
            out(n) = v(r, 1)
        End If
    Next r
    NumsOfColumn = n
End Function

Private Sub QuickSortD(ByRef a() As Double, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, p As Double, t As Double
    i = lo
    j = hi
    p = a((lo + hi) \ 2)
    Do While i <= j
        Do While a(i) < p
            i = i + 1
        Loop
        Do While a(j) > p
            j = j - 1
        Loop
        If i <= j Then
            t = a(i)
            a(i) = a(j)
            a(j) = t
            i = i + 1
            j = j - 1
        End If
    Loop
    If lo < j Then QuickSortD a, lo, j
    If i < hi Then QuickSortD a, i, hi
End Sub

Private Sub K2DensityRows(ByVal wsH As Object, ByRef sp As GSpec)
    Dim v() As Double, n As Long, i As Long, k As Long, mn As Double, mx As Double, m As Double, sd As Double, h As Double, x As Double, d As Double, u As Double, stepN As Long, cnt As Long
    n = NumsOfColumn(SourceColumn(ProfileIndex(sp.Y)), v)
    If n < 5 Then Exit Sub
    mn = v(1)
    mx = v(1)
    For i = 1 To n
        m = m + v(i)
        If v(i) < mn Then mn = v(i)
        If v(i) > mx Then mx = v(i)
    Next i
    m = m / n
    For i = 1 To n
        sd = sd + (v(i) - m) ^ 2
    Next i
    sd = Sqr(sd / (n - 1))
    If sd = 0 Then sd = 1
    h = 1.06 * sd * n ^ (-0.2)
    stepN = 1
    If n > 3000 Then stepN = n \ 3000 + 1
    K2Hdr wsH, Array(sp.Y, "Yoğunluk")
    For k = 0 To 59
        x = mn + (mx - mn) * k / 59
        d = 0
        cnt = 0
        For i = 1 To n Step stepN
            u = (x - v(i)) / h
            d = d + Exp(-0.5 * u * u)
            cnt = cnt + 1
        Next i
        wsH.Cells(4 + k, mKB).Value = Round(x, 4)
        wsH.Cells(4 + k, mKB + 1).Value = d / (cnt * h * 2.506628274631)
    Next k
    mKN = 60
End Sub

Private Sub K2EcdfRows(ByVal wsH As Object, ByRef sp As GSpec)
    Dim v() As Double, n As Long, k As Long, m As Long, idx As Long
    n = NumsOfColumn(SourceColumn(ProfileIndex(sp.Y)), v)
    If n < 3 Then Exit Sub
    QuickSortD v, 1, n
    m = IIf(n < 120, n, 120)
    K2Hdr wsH, Array(sp.Y, "Altında kalan")
    For k = 1 To m
        idx = 1 + Int((k - 1) * (n - 1) / (m - 1) + 0.5)
        wsH.Cells(3 + k, mKB).Value = v(idx)
        wsH.Cells(3 + k, mKB + 1).Value = idx / n
        wsH.Cells(3 + k, mKB + 1).NumberFormat = "0%"
    Next k
    mKN = m
End Sub

' ---------- Cinsiyet ----------

Public Function GenderSide(ByVal s As String) As String
    Select Case FoldTr(Trim$(s))
        Case "kadin", "k", "female", "f", "bayan", "kiz": GenderSide = "F"
        Case "erkek", "e", "male", "m", "bay": GenderSide = "M"
    End Select
End Function

Private Function GenderColumn(ByVal c As Long, ByRef fl As String, ByRef ml As String) As Boolean
    Dim p As Variant, i As Long, g As String, isLong As Boolean
    If mPKind(c) <> K_CAT Or mPUniq(c) < 2 Or mPUniq(c) > 3 Then Exit Function
    p = Split(mPVals(c), vbLf)
    For i = 0 To UBound(p)
        If Len(p(i)) > 0 Then
            g = GenderSide(CStr(p(i)))
            If g = "F" Then
                fl = p(i)
                If Len(p(i)) > 1 Then isLong = True
            ElseIf g = "M" Then
                ml = p(i)
                If Len(p(i)) > 1 Then isLong = True
            End If
        End If
    Next i
    If Len(fl) = 0 Or Len(ml) = 0 Then Exit Function
    GenderColumn = isLong Or InStr(FoldTr(mPNames(c)), "cinsiyet") > 0 Or InStr(FoldTr(mPNames(c)), "gender") > 0
End Function

Private Function FirstGenderCol(ByRef fl As String, ByRef ml As String) As Long
    Dim c As Long
    For c = 1 To mPN
        fl = ""
        ml = ""
        If GenderColumn(c, fl, ml) Then
            FirstGenderCol = c
            Exit Function
        End If
    Next c
End Function

Private Sub K2GenAgeRows(ByVal wsH As Object, ByRef sp As GSpec)
    Dim c As Long, fl As String, ml As String, a As Long, mn As Long, mx As Long, b As Long, r As Long, xr As String, ar As String
    c = ProfileIndex(sp.X)
    If Not GenderColumn(c, fl, ml) Then Exit Sub
    a = ProfileIndex(sp.Y)
    mn = Int(mPMin(a) / 10) * 10
    mx = Int(mPMax(a) / 10) * 10
    xr = SrcRef(c)
    ar = SrcRef(a)
    K2Hdr wsH, Array("Yaş", "Kadın", "Erkek", "Kadın (sayı)")
    For b = mx To mn Step -10
        r = r + 1
        wsH.Cells(3 + r, mKB).Value = "'" & b & "-" & (b + 9)
        wsH.Cells(3 + r, mKB + 3).Formula = "=COUNTIFS(" & xr & "," & Lit(fl) & "," & ar & ","">=" & b & """," & ar & ",""<" & (b + 10) & """)"
        wsH.Cells(3 + r, mKB + 1).Formula = "=-" & CellA(wsH, 3 + r, mKB + 3)
        wsH.Cells(3 + r, mKB + 2).Formula = "=COUNTIFS(" & xr & "," & Lit(ml) & "," & ar & ","">=" & b & """," & ar & ",""<" & (b + 10) & """)"
    Next b
    mKN = r
End Sub

' ---------- Ek çizimler ----------

Public Sub K2Draw3(ByVal ws As Object, ByVal wsH As Object, ByRef sp As GSpec, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal title As String, ByVal blue As Long, ByVal orange As Long)
    Dim ch As Object, s As Object, i As Long, mx As Double, k As Long
    Select Case sp.K
        Case "dot"
            Set ch = NewCh(ws, x, y, w, h, 65, title, False)
            Set s = AddSer(ch, wsH, 1)
            On Error Resume Next
            LineOff s
            s.MarkerStyle = 8
            s.MarkerSize = 9
            On Error GoTo 0
        Case "bottleneck"
            Set ch = NewCh(ws, x, y, w, h, 57, title, False)
            Set s = AddSer(ch, wsH, 1)
            FillSer s, blue
            On Error Resume Next
            ch.Axes(1).ReversePlotOrder = True
            mx = Application.WorksheetFunction.Max(wsH.Range(wsH.Cells(4, mKB + 1), wsH.Cells(3 + mKN, mKB + 1)))
            For i = 1 To mKN
                If wsH.Cells(3 + i, mKB + 1).Value = mx Then FillSer s.Points(i), orange
            Next i
            On Error GoTo 0
        Case "spectrum"
            Set ch = NewCh(ws, x, y, w, h, 59, title, True)
            For i = 1 To mKN
                Set s = ch.SeriesCollection.NewSeries
                s.Name = "='" & wsH.Name & "'!" & wsH.Cells(3 + i, mKB).Address
                s.Values = wsH.Cells(3 + i, mKB + 1)
            Next i
        Case "butterfly"
            Set ch = NewCh(ws, x, y, w, h, 58, title, True)
            Set s = AddSer(ch, wsH, 3)
            s.Name = sp.Y2
            FillSer s, orange
            FillSer AddSer(ch, wsH, 1), blue
            On Error Resume Next
            ch.ChartGroups(1).Overlap = 100
            ch.ChartGroups(1).GapWidth = 30
            ch.Axes(1).ReversePlotOrder = True
            ch.Axes(1).TickLabelPosition = -4134
            ch.Axes(2).TickLabels.NumberFormat = "#" & Application.International(4) & "##0;#" & Application.International(4) & "##0"
            On Error GoTo 0
        Case "targetActual"
            Set ch = NewCh(ws, x, y, w, h, 51, title, True)
            FillSer AddSer(ch, wsH, 1), blue
            FillSer AddSer(ch, wsH, 2), RGB(160, 165, 172)
        Case "deltaWf"
            Set ch = NewCh(ws, x, y, w, h, 52, title, False)
            Set s = AddSer(ch, wsH, 2)
            On Error Resume Next
            FillOff s
            LineOff s
            On Error GoTo 0
            FillSer AddSer(ch, wsH, 3), blue
            FillSer AddSer(ch, wsH, 4), orange
            On Error Resume Next
            ch.ChartGroups(1).GapWidth = 45
            ch.ChartGroups(1).Overlap = 100
            On Error GoTo 0
        Case "ring", "kpiRing"
            Set ch = NewCh(ws, x, y, w, h, -4120, title, False)
            Set s = ch.SeriesCollection.NewSeries
            s.XValues = wsH.Range(wsH.Cells(7, mKB), wsH.Cells(8, mKB))
            s.Values = wsH.Range(wsH.Cells(7, mKB + 1), wsH.Cells(8, mKB + 1))
            On Error Resume Next
            ch.ChartGroups(1).DoughnutHoleSize = 68
            FillSer s.Points(1), blue
            FillSer s.Points(2), RGB(225, 228, 232)
            ch.ChartTitle.Text = title & ": " & PctText(wsH.Cells(6, mKB + 1).Value)
            On Error GoTo 0
        Case "thermo"
            Set ch = NewCh(ws, x, y, w, h, 51, title, True)
            Set s = ch.SeriesCollection.NewSeries
            s.Name = sp.Y
            s.Values = wsH.Cells(4, mKB + 1)
            FillSer s, blue
            Set s = ch.SeriesCollection.NewSeries
            s.Name = sp.Y2
            s.Values = wsH.Cells(5, mKB + 1)
            s.ChartType = 65
            On Error Resume Next
            LineOff s
            s.MarkerStyle = -4115
            s.MarkerSize = 20
            ch.ChartGroups(1).GapWidth = 260
            ch.Axes(2).MinimumScale = 0
            On Error GoTo 0
        Case "stepDelta"
            Set ch = NewCh(ws, x, y, w, h, 4, title, False)
            Set s = AddSer(ch, wsH, 2)
            AddSer ch, wsH, 1
            On Error Resume Next
            ch.ChartGroups(1).HasUpDownBars = True
            ch.ChartGroups(1).UpBars.Format.Fill.ForeColor.RGB = blue
            ch.ChartGroups(1).DownBars.Format.Fill.ForeColor.RGB = orange
            LineOff ch.SeriesCollection(1)
            LineOff ch.SeriesCollection(2)
            On Error GoTo 0
        Case "forecast"
            Set ch = NewCh(ws, x, y, w, h, 4, title, True)
            For i = 1 To 4
                AddSer ch, wsH, i
            Next i
        Case "control"
            Set ch = NewCh(ws, x, y, w, h, 4, title, True)
            For i = 1 To 4
                AddSer ch, wsH, i
            Next i
        Case "roll12"
            Set ch = NewCh(ws, x, y, w, h, 4, title, False)
            FillSer AddSer(ch, wsH, 2), blue
        Case "bump"
            Set ch = NewCh(ws, x, y, w, h, 65, title, True)
            For i = 1 To mKC - 1
                AddSer ch, wsH, i
            Next i
            On Error Resume Next
            ch.Axes(2).ReversePlotOrder = True
            ch.Axes(2).MinimumScale = 1
            ch.Axes(2).MajorUnit = 1
            On Error GoTo 0
        Case "gantt"
            Set ch = NewCh(ws, x, y, w, h, 58, title, False)
            Set s = AddSer(ch, wsH, 1)
            On Error Resume Next
            FillOff s
            LineOff s
            On Error GoTo 0
            FillSer AddSer(ch, wsH, 2), blue
            On Error Resume Next
            ch.ChartGroups(1).GapWidth = 40
            ch.Axes(1).ReversePlotOrder = True
            ch.Axes(2).MinimumScale = Application.WorksheetFunction.Min(wsH.Range(wsH.Cells(4, mKB + 1), wsH.Cells(3 + mKN, mKB + 1)))
            ch.Axes(2).TickLabels.NumberFormat = "dd.mm.yy"
            On Error GoTo 0
        Case "density"
            Set ch = NewCh(ws, x, y, w, h, 1, title, False)
            FillSer AddSer(ch, wsH, 1), blue
        Case "ecdf"
            Set ch = NewCh(ws, x, y, w, h, 74, title, False)
            AddSer ch, wsH, 1
            On Error Resume Next
            ch.Axes(2).MinimumScale = 0
            ch.Axes(2).MaximumScale = 1
            On Error GoTo 0
        Case "regScatter"
            Set ch = NewCh(ws, x, y, w, h, -4169, title, False)
            Set s = AddSer(ch, wsH, 1)
            On Error Resume Next
            s.MarkerSize = 4
            With s.Trendlines.Add(Type:=-4132)
                .DisplayEquation = True
                .DisplayRSquared = True
            End With
            ch.Axes(1).HasTitle = True
            ch.Axes(1).AxisTitle.Text = sp.X
            ch.Axes(2).HasTitle = True
            ch.Axes(2).AxisTitle.Text = sp.Y
            On Error GoTo 0
        Case "genAge"
            Set ch = NewCh(ws, x, y, w, h, 58, title, True)
            FillSer AddSer(ch, wsH, 1), orange
            FillSer AddSer(ch, wsH, 2), blue
            On Error Resume Next
            ch.ChartGroups(1).Overlap = 100
            ch.ChartGroups(1).GapWidth = 25
            ch.Axes(1).ReversePlotOrder = True
            ch.Axes(1).TickLabelPosition = -4134
            ch.Axes(2).TickLabels.NumberFormat = "#" & Application.International(4) & "##0;#" & Application.International(4) & "##0"
            On Error GoTo 0
        Case "marimekko"
            ShapeMarimekko ws, wsH, x, y, w, h, title
        Case "varwidth"
            ShapeVarWidth ws, wsH, x, y, w, h, title
        Case "arrow"
            ShapeArrow ws, wsH, sp, x, y, w, h, title
        Case "milestone"
            ShapeMilestone ws, wsH, x, y, w, h, title
    End Select
End Sub

Private Function PaletteColor(ByVal i As Long) As Long
    PaletteColor = Array(RGB(42, 120, 214), RGB(232, 100, 45), RGB(29, 170, 122), RGB(238, 158, 0), RGB(232, 124, 166), RGB(0, 128, 0), RGB(140, 90, 200), RGB(160, 165, 172))(i Mod 8)
End Function

Private Sub ShapeTitle(ByVal ws As Object, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal txt As String)
    Dim t As Object
    Set t = ws.Shapes.AddTextbox(1, x, y, w, 20)
    t.TextFrame2.TextRange.Text = txt
    t.TextFrame2.TextRange.Font.Bold = True
    t.TextFrame2.TextRange.Font.Size = 12
    t.Line.Visible = False
    t.Fill.Visible = False
End Sub

Private Function SmallLabel(ByVal ws As Object, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal txt As String, ByVal center As Boolean) As Object
    Dim t As Object
    Set t = ws.Shapes.AddTextbox(1, x, y, w, 16)
    t.TextFrame2.TextRange.Text = txt
    t.TextFrame2.TextRange.Font.Size = 9
    t.TextFrame2.MarginLeft = 0
    t.TextFrame2.MarginRight = 0
    t.TextFrame2.MarginTop = 0
    t.TextFrame2.MarginBottom = 0
    If center Then t.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    t.Line.Visible = False
    t.Fill.Visible = False
    Set SmallLabel = t
End Function

Private Sub ShapeMarimekko(ByVal ws As Object, ByVal wsH As Object, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal title As String)
    Dim i As Long, j As Long, tot() As Double, T As Double, cx As Double, cw As Double, cy As Double, ch As Double, pH As Double, v As Double, b As Object
    ReDim tot(1 To mKN)
    For i = 1 To mKN
        For j = 1 To mKC - 1
            v = wsH.Cells(3 + i, mKB + j).Value
            If v > 0 Then tot(i) = tot(i) + v
        Next j
        T = T + tot(i)
    Next i
    If T = 0 Then Exit Sub
    ShapeTitle ws, x, y, w, title
    pH = h - 62
    cx = x
    For i = 1 To mKN
        cw = tot(i) / T * w
        cy = y + 24
        For j = 1 To mKC - 1
            v = wsH.Cells(3 + i, mKB + j).Value
            If v > 0 And tot(i) > 0 Then
                ch = v / tot(i) * pH
                Set b = ws.Shapes.AddShape(1, cx, cy, IIf(cw > 1, cw - 1, cw), IIf(ch > 1, ch - 1, ch))
                b.Fill.ForeColor.RGB = PaletteColor(j - 1)
                b.Line.Visible = False
                b.AlternativeText = wsH.Cells(3 + i, mKB).Text & ", " & wsH.Cells(3, mKB + j).Text & ": " & Format$(v, "#,##0")
                cy = cy + ch
            End If
        Next j
        If cw > 30 Then SmallLabel ws, cx, y + 24 + pH + 2, cw, wsH.Cells(3 + i, mKB).Text, True
        cx = cx + cw
    Next i
    cx = x
    For j = 1 To mKC - 1
        Set b = ws.Shapes.AddShape(1, cx, y + h - 16, 8, 8)
        b.Fill.ForeColor.RGB = PaletteColor(j - 1)
        b.Line.Visible = False
        SmallLabel ws, cx + 10, y + h - 19, 70, wsH.Cells(3, mKB + j).Text, False
        cx = cx + 84
    Next j
End Sub

Private Sub ShapeVarWidth(ByVal ws As Object, ByVal wsH As Object, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal title As String)
    Dim i As Long, T As Double, mx As Double, cx As Double, cw As Double, ch As Double, pH As Double, a As Double, b As Double, r As Object
    For i = 1 To mKN
        a = wsH.Cells(3 + i, mKB + 1).Value
        b = wsH.Cells(3 + i, mKB + 2).Value
        If a > 0 And b > 0 Then
            T = T + b
            If a > mx Then mx = a
        End If
    Next i
    If T = 0 Then Exit Sub
    ShapeTitle ws, x, y, w, title
    pH = h - 44
    cx = x
    For i = 1 To mKN
        a = wsH.Cells(3 + i, mKB + 1).Value
        b = wsH.Cells(3 + i, mKB + 2).Value
        If a > 0 And b > 0 Then
            cw = b / T * w
            ch = a / mx * pH
            Set r = ws.Shapes.AddShape(1, cx, y + 24 + pH - ch, IIf(cw > 1, cw - 1, cw), ch)
            r.Fill.ForeColor.RGB = PaletteColor(i - 1)
            r.Line.Visible = False
            r.AlternativeText = wsH.Cells(3 + i, mKB).Text
            If cw > 30 Then SmallLabel ws, cx, y + 24 + pH + 2, cw, wsH.Cells(3 + i, mKB).Text, True
            cx = cx + cw
        End If
    Next i
End Sub

Private Sub ShapeArrow(ByVal ws As Object, ByVal wsH As Object, ByRef sp As GSpec, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal title As String)
    Dim i As Long, mn As Double, mx As Double, a As Double, b As Double, rowH As Double, ly As Double, ln As Object, x0 As Double, pw As Double
    mn = 1E+300
    mx = -1E+300
    For i = 1 To mKN
        a = wsH.Cells(3 + i, mKB + 1).Value
        b = wsH.Cells(3 + i, mKB + 2).Value
        If a < mn Then mn = a
        If b < mn Then mn = b
        If a > mx Then mx = a
        If b > mx Then mx = b
    Next i
    If mx = mn Then mx = mn + 1
    ShapeTitle ws, x, y, w, title
    rowH = (h - 30) / mKN
    x0 = x + 110
    pw = w - 180
    For i = 1 To mKN
        a = wsH.Cells(3 + i, mKB + 1).Value
        b = wsH.Cells(3 + i, mKB + 2).Value
        ly = y + 26 + (i - 0.5) * rowH
        SmallLabel ws, x, ly - 7, 104, wsH.Cells(3 + i, mKB).Text, False
        Set ln = ws.Shapes.AddConnector(1, x0 + (b - mn) / (mx - mn) * pw, ly, x0 + (a - mn) / (mx - mn) * pw, ly)
        ln.Line.ForeColor.RGB = IIf(a >= b, RGB(42, 120, 214), RGB(232, 100, 45))
        ln.Line.Weight = 2
        ln.Line.EndArrowheadStyle = 2
        SmallLabel ws, x0 + pw + 8, ly - 7, 60, Format$(a, "#,##0"), False
    Next i
End Sub

Private Sub ShapeMilestone(ByVal ws As Object, ByVal wsH As Object, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal title As String)
    Dim i As Long, mid As Double, cx As Double, ln As Object, dot As Object, up As Boolean, ly As Double
    ShapeTitle ws, x, y, w, title
    mid = y + 24 + (h - 24) / 2
    Set ln = ws.Shapes.AddConnector(1, x + 6, mid, x + w - 6, mid)
    ln.Line.ForeColor.RGB = RGB(140, 145, 152)
    ln.Line.Weight = 2
    For i = 1 To mKN
        cx = x + 40 + (i - 1) * (w - 80) / IIf(mKN > 1, mKN - 1, 1)
        up = (i Mod 2 = 1)
        ly = IIf(up, mid - 44, mid + 30)
        Set dot = ws.Shapes.AddShape(9, cx - 5, mid - 5, 10, 10)
        dot.Fill.ForeColor.RGB = RGB(42, 120, 214)
        dot.Line.Visible = False
        SmallLabel ws, cx - 45, ly, 90, wsH.Cells(3 + i, mKB).Text, True
        SmallLabel ws, cx - 45, ly + 13, 90, wsH.Cells(3 + i, mKB + 1).Text, True
    Next i
End Sub

' ---------- Sayfaya yazılan türler ----------

Public Sub K2Corr()
    Dim ws As Object, c As Long, i As Long, j As Long, idx() As Long, n As Long, cs As Object
    ReDim idx(1 To mPN)
    For c = 1 To mPN
        If mPKind(c) = K_NUM And mPUniq(c) > 1 And n < 12 Then
            n = n + 1
            idx(n) = c
        End If
    Next c
    If n < 2 Then
        mKNote = "Korelasyon için en az iki sayı sütunu gerekir."
        Exit Sub
    End If
    Set ws = NewReport("Korelasyon")
    ws.Range("A1").Value = "Korelasyon matrisi"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    For i = 1 To n
        ws.Cells(3, 1 + i).Value = "'" & mPNames(idx(i))
        ws.Cells(3 + i, 1).Value = "'" & mPNames(idx(i))
        For j = 1 To n
            ws.Cells(3 + i, 1 + j).Formula = "=IFERROR(CORREL(" & SrcRef(idx(i)) & "," & SrcRef(idx(j)) & "),"""")"
            ws.Cells(3 + i, 1 + j).NumberFormat = "0.00"
        Next j
    Next i
    On Error Resume Next
    Set cs = ws.Range(ws.Cells(4, 2), ws.Cells(3 + n, 1 + n)).FormatConditions.AddColorScale(3)
    cs.ColorScaleCriteria(1).Type = 0
    cs.ColorScaleCriteria(1).Value = -1
    cs.ColorScaleCriteria(1).FormatColor.Color = RGB(232, 100, 45)
    cs.ColorScaleCriteria(2).Type = 0
    cs.ColorScaleCriteria(2).Value = 0
    cs.ColorScaleCriteria(2).FormatColor.Color = RGB(255, 255, 255)
    cs.ColorScaleCriteria(3).Type = 0
    cs.ColorScaleCriteria(3).Value = 1
    cs.ColorScaleCriteria(3).FormatColor.Color = RGB(42, 120, 214)
    ws.Range(ws.Cells(3, 1), ws.Cells(3 + n, 1 + n)).Columns.AutoFit
    On Error GoTo 0
End Sub

Public Sub K2Season(ByRef sp As GSpec)
    Dim ws As Object, c As Long, y0 As Long, y1 As Long, y As Long, m As Long, r As Long, dr As String, yr As String, cr As String, a As Variant, cs As Object
    c = ProfileIndex(sp.X)
    y0 = Year(mPMin(c))
    y1 = Year(mPMax(c))
    dr = SrcByName(sp.X)
    yr = YRefOf(sp.Y)
    Set ws = NewReport("Mevsimsellik")
    ws.Range("A1").Value = "'" & K2SpecText(sp)
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    a = Array("Oca", "Şub", "Mar", "Nis", "May", "Haz", "Tem", "Ağu", "Eyl", "Eki", "Kas", "Ara")
    ws.Cells(3, 1).Value = "Yıl"
    For m = 1 To 12
        ws.Cells(3, 1 + m).Value = a(m - 1)
    Next m
    r = 3
    For y = y0 To y1
        r = r + 1
        ws.Cells(r, 1).Value = y
        For m = 1 To 12
            cr = PerCrit(dr, "DATE(" & y & "," & m & ",1)", "DATE(" & y & "," & (m + 1) & ",1)")
            ws.Cells(r, 1 + m).Formula = "=IF(COUNTIFS(" & cr & ")=0,""""," & ValF(yr, sp.Agg, cr) & ")"
            ws.Cells(r, 1 + m).NumberFormat = "#,##0"
        Next m
    Next y
    On Error Resume Next
    ws.Range(ws.Cells(3, 1), ws.Cells(3, 13)).Font.Bold = True
    Set cs = ws.Range(ws.Cells(4, 2), ws.Cells(r, 13)).FormatConditions.AddColorScale(2)
    cs.ColorScaleCriteria(1).FormatColor.Color = RGB(235, 242, 251)
    cs.ColorScaleCriteria(2).FormatColor.Color = RGB(37, 106, 191)
    On Error GoTo 0
End Sub

Public Sub K2SmallMult(ByRef sp As GSpec)
    Dim tmp As GSpec
    tmp = sp
    tmp.X = sp.X2
    tmp.X2 = sp.X
    K2SparkTable tmp
End Sub

Public Sub K2KpiMore(ByVal ws As Object, ByVal wsH As Object, ByRef sp As GSpec)
    Dim d As Long, lbl As String, ag2 As String, ve As String, dc As Long, s2 As GSpec, done As String, k As Long, fl As String, ml As String, c As Long, xr As String
    d = KpiNext(ws)
    lbl = ValueCaption(sp)
    If Len(sp.Y2) > 0 Then
        ag2 = IIf(mPSum(ProfileIndex(sp.Y2)), "sum", "mean")
        ve = "IFERROR(" & TotF(sp.Y, sp.Agg) & "/" & TotF(sp.Y2, ag2) & ",0)"
    End If
    Select Case sp.K
        Case "kpiSeg"
            KpiPut ws, d, lbl, "=" & TotF(sp.Y, sp.Agg), "#,##0"
            ws.Cells(4, d).Formula = "=REPT(""" & ChrW$(9632) & " "",MIN(5,MAX(0,INT(" & ve & "*5))))&REPT(""" & ChrW$(9633) & " "",5-MIN(5,MAX(0,INT(" & ve & "*5))))"
        Case "kpiDuo"
            KpiPut ws, d, ValueCaption(sp), "=" & TotF(sp.Y, sp.Agg), "#,##0"
            KpiPut ws, d + 4, AggName(ag2) & " " & sp.Y2, "=" & TotF(sp.Y2, ag2), "#,##0"
            KpiPut ws, d + 8, "Fark", "=" & TotF(sp.Y, sp.Agg) & "-" & TotF(sp.Y2, ag2), "#,##0"
            ws.Cells(4, d + 8).Formula = "=" & ve & "-1"
            ws.Cells(4, d + 8).NumberFormat = "+0.0%;-0.0%;0.0%"
        Case "kpiBars", "kpiBelow", "kpiArea"
            KpiPut ws, d, lbl, "=" & TotF(sp.Y, sp.Agg), "#,##0"
            dc = FirstDateCol()
            If dc = 0 Then
                mKNote = "Tarih sütunu olmadığı için seyir gösterilemedi."
                Exit Sub
            End If
            s2 = sp
            s2.X = mPNames(dc)
            s2.K = "tLine"
            K2Helper wsH, s2
            On Error Resume Next
            ws.Range(ws.Cells(4, d), ws.Cells(4, d + 2)).Merge
            ws.Cells(4, d).SparklineGroups.Add IIf(sp.K = "kpiArea", 1, 2), wsH.Range(wsH.Cells(4, mKB + 1), wsH.Cells(3 + mKN, mKB + 1)).Address(True, True, 1, True)
            On Error GoTo 0
        Case "genCard", "genPicto"
            c = ProfileIndex(sp.X)
            If Not GenderColumn(c, fl, ml) Then Exit Sub
            xr = SrcRef(c)
            If sp.K = "genCard" Then
                KpiPut ws, d, "Kadın", "=COUNTIF(" & xr & "," & Lit(fl) & ")/ROWS(" & xr & ")", "0.0%"
                ws.Cells(4, d).Formula = "=COUNTIF(" & xr & "," & Lit(fl) & ")"
                KpiPut ws, d + 4, "Erkek", "=COUNTIF(" & xr & "," & Lit(ml) & ")/ROWS(" & xr & ")", "0.0%"
                ws.Cells(4, d + 4).Formula = "=COUNTIF(" & xr & "," & Lit(ml) & ")"
            Else
                k = 0
                KpiPut ws, d, "10 kişiden", "=REPT(""" & ChrW$(9679) & """,ROUND(COUNTIF(" & xr & "," & Lit(fl) & ")/(COUNTIF(" & xr & "," & Lit(fl) & ")+COUNTIF(" & xr & "," & Lit(ml) & "))*10,0))&REPT(""" & ChrW$(9675) & """,10-ROUND(COUNTIF(" & xr & "," & Lit(fl) & ")/(COUNTIF(" & xr & "," & Lit(fl) & ")+COUNTIF(" & xr & "," & Lit(ml) & "))*10,0))", ""
                ws.Cells(4, d).Value = "Dolu: kadın, boş: erkek"
            End If
    End Select
End Sub

' ---------- Çevrimdışı haritalar ----------

Private Function B36(ByVal s As String) As Long
    Dim a As Long, b As Long
    a = InStr("0123456789abcdefghijklmnopqrstuvwxyz", Left$(s, 1)) - 1
    b = InStr("0123456789abcdefghijklmnopqrstuvwxyz", Mid$(s, 2, 1)) - 1
    B36 = a * 36 + b
End Function

Public Function MapHeader(ByVal id As String, ByRef w As Long, ByRef h As Long) As Variant
    Dim d As String, p As Long, q As Long
    d = MapData(id)
    If Len(d) = 0 Then
        MapHeader = Array()
        Exit Function
    End If
    p = InStr(d, "|")
    q = InStr(p + 1, d, vbLf)
    w = CLng(Left$(d, p - 1))
    h = CLng(Mid$(d, p + 1, q - p - 1))
    MapHeader = Split(Mid$(d, q + 1), vbLf)
End Function

Public Function SynCached(ByVal nm As String) As String
    Dim p As Long, k As Long
    If Len(nm) = 0 Then Exit Function
    p = InStr(mSynNames, vbLf & nm & vbTab)
    If p > 0 Then
        k = CLng(Mid$(mSynNames, p + Len(nm) + 2, InStr(p + Len(nm) + 2, mSynNames, vbLf) - p - Len(nm) - 2))
        SynCached = mSynVals(k)
        Exit Function
    End If
    If mSynN = 0 Then
        ReDim mSynVals(1 To 512)
        mSynNames = vbLf
    End If
    If mSynN >= 512 Then
        SynCached = SynonymsOf(nm)
        Exit Function
    End If
    mSynN = mSynN + 1
    mSynVals(mSynN) = SynonymsOf(nm)
    mSynNames = mSynNames & nm & vbTab & mSynN & vbLf
    SynCached = mSynVals(mSynN)
End Function

Public Function MapFoldNames(ByVal id As String) As String
    Dim lines As Variant, i As Long, w As Long, h As Long, a As Variant, j As Long, s As String, pos As Long
    pos = InStr(mFoldIds, "|" & id & ":")
    If pos > 0 Then
        MapFoldNames = mFoldVals(CLng(Mid$(mFoldIds, pos + Len(id) + 2, InStr(pos + 1, mFoldIds & "|", "|") - pos - Len(id) - 2)))
        Exit Function
    End If
    lines = MapHeader(id, w, h)
    s = "|"
    For i = 0 To UBound(lines)
        a = Split(Left$(lines(i), InStr(lines(i), "|") - 1), "/")
        For j = 0 To UBound(a)
            s = s & FoldTr(CStr(a(j))) & "|"
        Next j
    Next i
    MapFoldNames = s
    j = 0
    If Len(mFoldIds) > 0 Then j = UBound(Split(mFoldIds, "|"))
    If j < 19 Then
        mFoldVals(j + 1) = s
        mFoldIds = mFoldIds & "|" & id & ":" & (j + 1)
    End If
End Function

Public Function GeoFitShare(ByVal joined As String, ByVal id As String) As Double
    Dim p As Variant, i As Long, n As Long, hit As Long, list As String
    list = MapFoldNames(id)
    p = Split(joined, vbLf)
    For i = 0 To UBound(p)
        If Len(p(i)) > 0 Then
            n = n + 1
            If InStr(list, "|" & FoldTr(CStr(p(i))) & "|") > 0 Then hit = hit + 1
        End If
    Next i
    If n >= 2 And hit >= 2 Then GeoFitShare = hit / n
End Function

Private Function RampColor(ByVal f As Double) As Long
    Dim r As Long, g As Long, b As Long
    If f < 0 Then f = 0
    If f > 1 Then f = 1
    r = 205 + (20 - 205) * f
    g = 226 + (72 - 226) * f
    b = 251 + (150 - 251) * f
    RampColor = RGB(r, g, b)
End Function

Private Function RingShape(ByVal ws As Object, ByVal enc As String, ByVal ox As Double, ByVal oy As Double, ByVal sc As Double) As Object
    Dim fb As Object, i As Long, n As Long
    n = Len(enc) \ 4
    If n < 3 Then Exit Function
    Set fb = ws.Shapes.BuildFreeform(0, ox + B36(Mid$(enc, 1, 2)) * sc, oy + B36(Mid$(enc, 3, 2)) * sc)
    For i = 1 To n - 1
        fb.AddNodes 0, 0, ox + B36(Mid$(enc, i * 4 + 1, 2)) * sc, oy + B36(Mid$(enc, i * 4 + 3, 2)) * sc
    Next i
    fb.AddNodes 0, 0, ox + B36(Mid$(enc, 1, 2)) * sc, oy + B36(Mid$(enc, 3, 2)) * sc
    Set RingShape = fb.ConvertToShape
End Function

' Bölge adına göre değer: il sütunu, Türkiye'de bölge adı da olabilir
Public Function MapValueOf(ByVal id As String, ByVal nameCell As String, ByRef keys() As String, ByRef vals() As Double, ByVal n As Long, ByRef found As Boolean, ByRef label As String) As Double
    Dim a As Variant, j As Long, i As Long, f As String, reg As String
    found = False
    a = Split(nameCell, "/")
    For j = 0 To UBound(a)
        f = FoldTr(CStr(a(j)))
        For i = 1 To n
            If keys(i) = f Then
                found = True
                label = keys(i)
                MapValueOf = vals(i)
                Exit Function
            End If
        Next i
    Next j
    If id = "tr" Then
        reg = IlRegion(FoldTr(CStr(a(0))))
        If Len(reg) > 0 Then
            For i = 1 To n
                If keys(i) = reg Then
                    found = True
                    label = keys(i)
                    MapValueOf = vals(i)
                    Exit Function
                End If
            Next i
        End If
    End If
End Function

Public Sub MapDraw(ByVal ws As Object, ByVal id As String, ByRef names() As String, ByRef vals() As Double, ByVal n As Long, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal title As String, ByVal bubble As Boolean)
    Dim lines As Variant, i As Long, k As Long, mw As Long, mh As Long, sc As Double, ox As Double, oy As Double, keys() As String, mn As Double, mx As Double, parts As Variant, rings As Variant, r As Long, sh As Object, v As Double, fnd As Boolean, lbl As String, nm As String, cx As Double, cy As Double, cnt As Long, list() As String, nS As Long, grp As Object, cc As Long, bx() As Double, byy() As Double, bv() As Double, bn() As String
    lines = MapHeader(id, mw, mh)
    If n = 0 Then Exit Sub
    ReDim keys(1 To n)
    mn = vals(1)
    mx = vals(1)
    For k = 1 To n
        keys(k) = FoldTr(names(k))
        If vals(k) < mn Then mn = vals(k)
        If vals(k) > mx Then mx = vals(k)
    Next k
    ShapeTitle ws, x, y, w, title
    sc = (h - 44) / mh
    If mw * sc > w Then sc = w / mw
    ox = x + (w - mw * sc) / 2
    oy = y + 24
    ReDim list(0 To 3000)
    For i = 0 To UBound(lines)
        parts = Split(lines(i), "|")
        nm = Split(parts(0), "/")(0)
        v = MapValueOf(id, CStr(parts(0)), keys, vals, n, fnd, lbl)
        rings = Split(parts(1), ",")
        For r = 0 To UBound(rings)
            Set sh = RingShape(ws, CStr(rings(r)), ox, oy, sc)
            If Not sh Is Nothing Then
                sh.Line.ForeColor.RGB = RGB(255, 255, 255)
                sh.Line.Weight = 0.25
                If fnd And Not bubble Then
                    sh.Fill.ForeColor.RGB = RampColor(IIf(mx > mn, (v - mn) / IIf(mx > mn, mx - mn, 1), 0.5))
                    sh.AlternativeText = nm & ": " & Format$(v, "#,##0.##")
                    On Error Resume Next
                    ws.Hyperlinks.Add sh, "", "'" & ws.Name & "'!A1", nm & ": " & Format$(v, "#,##0.##")
                    On Error GoTo 0
                Else
                    sh.Fill.ForeColor.RGB = RGB(226, 226, 222)
                    sh.AlternativeText = nm
                End If
                sh.Name = "Harita_" & id & "_" & i & "_" & r & "_" & Format$(Now, "hhmmss")
                If nS <= 3000 Then
                    list(nS) = sh.Name
                    nS = nS + 1
                End If
                If bubble And fnd And r = 0 Then
                    cx = sh.Left + sh.Width / 2
                    cy = sh.Top + sh.Height / 2
                    cc = cc + 1
                    If cc = 1 Then ReDim bx(1 To UBound(lines) + 1): ReDim byy(1 To UBound(lines) + 1): ReDim bv(1 To UBound(lines) + 1): ReDim bn(1 To UBound(lines) + 1)
                    bx(cc) = cx
                    byy(cc) = cy
                    bv(cc) = v
                    bn(cc) = nm
                End If
            End If
        Next r
    Next i
    If nS > 1 Then
        On Error Resume Next
        ReDim Preserve list(0 To nS - 1)
        Set grp = ws.Shapes.Range(list).Group
        grp.Name = "Harita_" & id & "_" & Format$(Now, "hhmmss")
        On Error GoTo 0
    End If
    If bubble Then
        Dim rad As Double, ov As Object
        For k = 1 To cc
            rad = 3 + Sqr(IIf(mx > 0, IIf(bv(k) > 0, bv(k), 0) / mx, 0)) * 22
            Set ov = ws.Shapes.AddShape(9, bx(k) - rad, byy(k) - rad, rad * 2, rad * 2)
            ov.Fill.ForeColor.RGB = RGB(42, 120, 214)
            ov.Fill.Transparency = 0.35
            ov.Line.ForeColor.RGB = RGB(30, 90, 170)
            ov.AlternativeText = bn(k) & ": " & Format$(bv(k), "#,##0.##")
            On Error Resume Next
            ws.Hyperlinks.Add ov, "", "'" & ws.Name & "'!A1", bn(k) & ": " & Format$(bv(k), "#,##0.##")
            On Error GoTo 0
        Next k
    End If
    If Not bubble Then
        SmallLabel ws, x, y + h - 16, 90, Format$(mn, "#,##0"), False
        Dim q As Long, sw As Object
        For q = 0 To 5
            Set sw = ws.Shapes.AddShape(1, x + 70 + q * 18, y + h - 14, 18, 8)
            sw.Fill.ForeColor.RGB = RampColor(q / 5)
            sw.Line.Visible = False
        Next q
        SmallLabel ws, x + 184, y + h - 16, 90, Format$(mx, "#,##0"), False
    End If
End Sub

Public Sub K2MapPlace(ByVal ws As Object, ByVal wsH As Object, ByRef sp As GSpec, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double)
    Dim names() As String, vals() As Double, n As Long, id As String
    n = TopCats(sp.X, sp.Y, sp.Agg, 500, names, vals)
    id = K2MapId(sp.K)
    K2CatRows wsH, sp, 500, False
    If mNoDraw Or n = 0 Then Exit Sub
    MapDraw ws, id, names, vals, n, x, y, w, h, K2SpecText(sp), sp.K = "mapBub"
End Sub

Private Function K2MapId(ByVal k As String) As String
    Select Case k
        Case "mapTR", "mapBub": K2MapId = "tr"
        Case "world": K2MapId = "world"
        Case Else: K2MapId = LCase$(Mid$(k, 4))
    End Select
End Function
Private Function K2IsGeo(ByVal k As String) As Boolean
    K2IsGeo = (k = "world" Or k = "mapBub" Or (Left$(k, 3) = "map" And Len(k) = 5))
End Function

' Tek satırda yazılabilen basit formüller menüde gösterilmez. Eski senaryolar çalışsın diye kodda durur.
Public Function CmdHidden(ByVal cmd As String) As Boolean
    Dim s As String
    s = "|F_Toplam|F_Ortalama|F_Say|F_DoluSay|F_Mak|F_Min|F_Kirp|F_Birlestir|F_Buyuk|F_Kucuk|F_Yazim|F_Soldan|F_Sagdan|F_Parcaal|F_Uzunluk|F_SayiyaCevir|F_Yil|F_Ay|F_Gun|F_BugunFark|F_TarihFarki|F_Yuvarla|F_Pay|F_YuzdeDegisim|F_Sira|F_YurumeToplam|F_Temizle|F_YerineKoy|F_YinelenenSay|F_EsitMi|F_Ceyrek|F_Hafta|F_HaftaGunu|F_AySonu|F_AyEkle|F_IsGunu|"
    s = s & "F_Mutlak|F_Tamsayi|F_YukariYuvarla|F_AsagiYuvarla|F_Mod|F_ArtiYuzde|F_Medyan|F_StdSapma|F_AltToplam|F_Bul|F_IlkKelime|F_BosMu|F_SayiMi|F_Arada|F_IkiSutun|F_SatirHesap|F_Karekok|F_Kuvvet|F_Tavan|F_Taban|F_YilAy|F_IsGunuEkle|F_TarihYap|F_Yas|F_Kur|F_KdvDahil|F_KdvHaric|F_Taksit|F_EnCok|F_Varyans|F_Ceyrek1|F_Ceyrek3|"
    s = s & "F_CumleDuzeni|F_BasaSona|F_Iceriyor|F_TarihKontrol|F_YilCeyrek|F_AyBasi|F_OncekiFark|F_Olcekle|F_EnBuyugeOran|F_GrupSay|F_AralikGrubu|F_Oran|"
    ' Excel'in kendisinin tek adımda yaptığı işler menüde tekrar verilmez (Özel Git, koşullu biçim, tablo biçimi, PDF, izleme okları,
    ' bağlantıları düzenle, değer olarak yapıştır, Excel'in hazır grafik türleri). Kod duruyor; eski senaryolar çalışır.
    s = s & "X_YinelenenVurgula|X_BenzersizVurgula|X_BenzersizListe|X_SatirRenklendir|X_FormulluSec|X_SabitSec|X_BosSec|X_GorunurSec|X_GizliSayfalarAc|X_Madde|X_PdfAktar|"
    s = s & "X_OncuIz|X_ArdilIz|X_IzTemizle|X_FormulGoster|X_OtoSigdir|X_TabloBicim|X_OnayKutusu|X_AcilirListe|X_DisBaglanti|X_BaglantiKir|X_Dongusel|F_DegereCevir|"
    s = s & "K_line|K_bar|K_column|K_pie|K_donut|K_area|K_scatter|K_stackC|K_stack100C|K_stackB|K_stack100B|K_cluster|K_lineMark|K_lineStack|K_area100|K_multiLine|"
    s = s & "K_treemap|K_sunburst|K_funnel|K_waterfall|K_hist|K_box|K_bubble|K_radar|K_radarFill|K_pareto|K_combo|K_scatterL|"
    CmdHidden = (InStr(s, "|" & cmd & "|") > 0)
End Function

Public Function VisibleInRange(ByVal items As Variant, ByVal first As Long, ByVal last As Long) As Variant
    Dim out() As Long, n As Long, i As Long
    ReDim out(0 To last - first + 1)
    For i = first To last
        If Not CmdHidden(CStr(Split(items(i), "|")(0))) Then
            n = n + 1
            out(n) = i
        End If
    Next i
    out(0) = n
    VisibleInRange = out
End Function

Public Function VisibleCommandCount() As Long
    Dim gr As Variant, items As Variant, k As Long, g As Variant
    gr = MenuGroups()
    items = CommandList()
    For k = 0 To UBound(gr)
        g = Split(gr(k), "|")
        VisibleCommandCount = VisibleCommandCount + VisibleInRange(items, CLng(g(1)), CLng(g(2)))(0)
    Next k
End Function

' ---------- Kolay kullanım: otomatik sütun seçimi ----------

Private Function BestCat(ByVal avoid As Long) As Long
    Dim c As Long, best As Long
    For c = 1 To mPN
        If mPKind(c) = K_CAT And c <> avoid And mPUniq(c) >= 2 And mPUniq(c) <= 30 Then
            If best = 0 Then
                best = c
            ElseIf mPUniq(c) > mPUniq(best) Then
                best = c
            End If
        End If
    Next c
    If best = 0 Then best = WordCol(K_CAT, "", avoid)
    BestCat = best
End Function

Private Function BestGoal(ByVal m As Long) As Long
    Dim c As Long
    ' Önce değer (plan çifti), sonra başlık + gevşek değer kontrolü (Otorol)
    c = RpGoal(m)
    If c > 0 Then
        BestGoal = c
        Exit Function
    End If
    For c = 1 To mPN
        If mPKind(c) = K_NUM And c <> m And mPUniq(c) > 1 Then
            If WordHit(FoldTr(mPNames(c)), "hedef,butce,plan,target,budget") Then
                BestGoal = c
                Exit Function
            End If
        End If
    Next c
    For c = 1 To mPN
        If mPKind(c) = K_NUM And c <> m And mPUniq(c) > 1 Then
            BestGoal = c
            Exit Function
        End If
    Next c
End Function

' Soru sormadan en uygun sütunları seçer. Uygun sütun yoksa eksik olanı söyler.
Public Function K2AutoSpec(ByRef sp As GSpec, ByVal id As String, ByRef missing As String) As Boolean
    Dim nd As String, d As Long, d2 As Long, t As Long, t2 As Long, m As Long, m2 As Long, g As Long, fl As String, ml As String, c As Long, mapId As String
    nd = K2Need(id)
    sp.Kind = "k2"
    sp.K = id
    d = BestCat(0)
    d2 = BestCat(d)
    t = FirstDateCol()
    t2 = SecondDateCol()
    m = BestMeasure()
    If m > 0 Then m2 = BestGoal(m)
    Select Case nd
        Case "x", "xnum"
            If d = 0 Then missing = "kategori sütunu"
            If d > 0 Then sp.X = mPNames(d)
        Case "xx2"
            If d = 0 Or d2 = 0 Then missing = "iki kategori sütunu"
            If Len(missing) = 0 Then
                sp.X = mPNames(d)
                sp.X2 = mPNames(d2)
            End If
        Case "d"
            If t = 0 Then missing = "tarih sütunu"
            If t > 0 Then sp.X = mPNames(t)
        Case "dx2"
            If t = 0 Or d = 0 Then missing = "tarih ve kategori sütunu"
            If Len(missing) = 0 Then
                sp.X = mPNames(t)
                sp.X2 = mPNames(d)
            End If
        Case "xd"
            If t = 0 Or d = 0 Then missing = "kategori ve tarih sütunu"
            If Len(missing) = 0 Then
                sp.X = mPNames(d)
                sp.X2 = mPNames(t)
            End If
        Case "xdd"
            If d = 0 Or t = 0 Or t2 = 0 Then missing = "bir kategori ve iki tarih sütunu"
            If Len(missing) = 0 Then
                sp.X = mPNames(d)
                sp.X2 = mPNames(t)
                sp.X3 = mPNames(t2)
            End If
        Case "xnum2"
            If d = 0 Or m = 0 Or m2 = 0 Then missing = "bir kategori ve iki sayı sütunu"
            If Len(missing) = 0 Then sp.X = mPNames(d)
        Case "dnum2"
            If t = 0 Or m = 0 Or m2 = 0 Then missing = "bir tarih ve iki sayı sütunu"
            If Len(missing) = 0 Then sp.X = mPNames(t)
        Case "num2", "num2g"
            If m = 0 Or m2 = 0 Then missing = "iki sayı sütunu"
        Case "y", "yraw"
            If m = 0 Then missing = "sayı sütunu"
        Case "nums"
            If m = 0 Or m2 = 0 Then missing = "iki sayı sütunu"
        Case "il"
            g = GeoColumnFor(1)
            If g = 0 Then missing = "il adlarından oluşan sütun"
            If g > 0 Then sp.X = mPNames(g)
        Case "gmap"
            mapId = K2MapId(id)
            For c = 1 To mPN
                If mPKind(c) = K_CAT And Len(mPVals(c)) > 0 Then
                    If GeoFitShare(mPVals(c), mapId) >= 0.6 Or (mapId = "tr" And RegionShare(mPVals(c)) >= 0.6) Then
                        sp.X = mPNames(c)
                        Exit For
                    End If
                End If
            Next c
            If Len(sp.X) = 0 Then missing = "bu haritanın bölge adlarıyla eşleşen sütun"
        Case "gen", "gennum"
            g = FirstGenderCol(fl, ml)
            If g = 0 Then missing = "Kadın ve Erkek değerli cinsiyet sütunu"
            If g > 0 Then sp.X = mPNames(g)
    End Select
    If Len(missing) > 0 Then Exit Function
    Select Case nd
        Case "nums"
        Case "num2"
            sp.X = mPNames(m)
            sp.Y = mPNames(m2)
        Case "gen"
            sp.Agg = "count"
        Case "gennum"
            For c = 1 To mPN
                If mPKind(c) = K_NUM Then
                    If WordHit(FoldTr(mPNames(c)), "yas,age") Then sp.Y = mPNames(c)
                End If
            Next c
            If Len(sp.Y) = 0 And m > 0 Then sp.Y = mPNames(m)
            If Len(sp.Y) = 0 Then
                missing = "yaş sütunu"
                Exit Function
            End If
        Case "yraw"
            sp.Y = mPNames(m)
        Case Else
            If m > 0 Then
                sp.Y = mPNames(m)
                If nd = "xnum2" Or nd = "dnum2" Or nd = "num2g" Then sp.Y2 = mPNames(m2)
                sp.Agg = K2DefaultAgg(id, m)
            Else
                If nd = "xnum" Or nd = "y" Then
                    missing = "sayı sütunu"
                    Exit Function
                End If
                sp.Agg = "count"
            End If
    End Select
    K2AutoSpec = True
End Function

' Evet: çiz. Hayır: sütunları sor. İptal: vazgeç.
Private Function K2Confirm(ByVal summary As String) As Long
    K2Confirm = MsgBox(summary & vbCrLf & vbCrLf & "Evet: böyle çiz" & vbCrLf & "Hayır: sütunları ben seçeyim", vbYesNoCancel + vbQuestion, "Otopano")
End Function

' ---------- Komut arama ----------

Public Function CommandMatches(ByVal query As String, ByRef found() As String) As Long
    Dim items As Variant, gr As Variant, k As Long, g As Variant, vis As Variant, i As Long, p As Variant, hay As String, toks As Variant, t As Long, ok As Boolean, n As Long, seen As String
    items = CommandList()
    gr = MenuGroups()
    toks = Split(FoldTr(Trim$(query)), " ")
    ReDim found(1 To UBound(items) + 1)
    For k = 0 To UBound(gr)
        g = Split(gr(k), "|")
        vis = VisibleInRange(items, CLng(g(1)), CLng(g(2)))
        For i = 1 To vis(0)
            p = Split(items(vis(i)), "|")
            hay = " " & FoldTr(p(1) & " " & p(UBound(p)) & " " & DisplayGroup(CStr(g(0))) & " " & LX(DisplayGroup(CStr(g(0)))) & " " & CmdAlias(CStr(p(0))))
            ok = True
            For t = 0 To UBound(toks)
                If Len(toks(t)) > 0 Then
                    If InStr(hay, " " & toks(t)) = 0 And InStr(hay, toks(t)) = 0 Then ok = False
                End If
            Next t
            If ok And InStr(seen, "|" & p(0) & "|") = 0 Then
                seen = seen & "|" & p(0) & "|"
                n = n + 1
                found(n) = items(vis(i))
            End If
        Next i
    Next k
    ' Menüde gizli tutulan formül komutları da başka adlarıyla (CmdAlias) aranınca bulunur
    For k = 0 To UBound(gr)
        g = Split(gr(k), "|")
        For i = CLng(g(1)) To CLng(g(2))
            p = Split(items(i), "|")
            If CmdHidden(CStr(p(0))) And Len(CmdAlias(CStr(p(0)))) > 0 Then
                hay = " " & FoldTr(p(1) & " " & p(UBound(p)) & " " & CmdAlias(CStr(p(0))))
                ok = True
                For t = 0 To UBound(toks)
                    If Len(toks(t)) > 0 Then
                        If InStr(hay, toks(t)) = 0 Then ok = False
                    End If
                Next t
                If ok And InStr(seen, "|" & p(0) & "|") = 0 Then
                    seen = seen & "|" & p(0) & "|"
                    n = n + 1
                    found(n) = items(i)
                End If
            End If
        Next i
    Next k
    CommandMatches = n
End Function

Public Sub X_KomutAra()
    Dim q As String, found() As String, n As Long, i As Long, s As String, ans As String, k As Long
    If Not AskTextUI("Ne yapmak istiyorsun? Birkaç kelime yaz." & vbCrLf & "Örnek: barkod, boş satır, düşeyara, pasta, gantt", "", q) Then Exit Sub
    If Len(Trim$(q)) = 0 Then Exit Sub
    n = CommandMatches(q, found)
    If n = 0 Then
        Say "Bu kelimelerle komut bulunamadı. Daha kısa yazmayı dene."
        Exit Sub
    End If
    k = 1
    If n > 1 Then
        If n > 25 Then s = "İlk 25 sonuç gösteriliyor." & vbCrLf
        For i = 1 To IIf(n > 25, 25, n)
            s = s & i & " = " & Split(found(i), "|")(1) & vbCrLf
        Next i
        If Not AskTextUI("Hangisi?" & vbCrLf & vbCrLf & s, "1", ans) Then Exit Sub
        If Not IsDigitsOnly(Trim$(ans)) Then Exit Sub
        k = CLng(Trim$(ans))
        If k < 1 Or k > n Or k > 25 Then Exit Sub
    End If
    RunCommand CStr(Split(found(k), "|")(0))
End Sub

' Menülerde aynı konudaki gruplar tek başlıkta toplanır
Public Function DisplayGroup(ByVal g As String) As String
    Select Case g
        Case "Arama: ek": DisplayGroup = "Arama ve koşullu hesap"
        Case "Mantık: ek": DisplayGroup = "Mantık"
        Case "Metin: ek", "Metin: kelime ve işaret": DisplayGroup = "Metin"
        Case "Tarih: ek", "Tarih: ad ve iş günü", "Tarih: araçlar": DisplayGroup = "Tarih"
        Case "Sayı", "Sayı: ek", "Sayı: sütun hesabı", "İstatistik satırı", "İstatistik ve sütun hesabı": DisplayGroup = "Sayı ve istatistik"
        Case "Toplam satırı", "Toplam satırı: ek": DisplayGroup = "Sayı ve istatistik"
        Case "Formül denetimi", "Formül denetimi: ek": DisplayGroup = "Denetim araçları"
        Case "Formül denetimi: vurgula": DisplayGroup = "Vurgula"
        Case "Formül denetimi: liste": DisplayGroup = "Listele ve özetle"
        Case "Pratik: ek", "Hızlı": DisplayGroup = "Pratik"
        Case "Temizleme (seçim)", "Temizle ve ayıkla: ek": DisplayGroup = "Temizleme"
        Case "Karşılaştırma ve renk": DisplayGroup = "Karşılaştır"
        Case "Özet ve dönüştürme", "Birleştir ve özetle": DisplayGroup = "Birleştir ve özetle"
        Case "Ayıklama ve maskeleme": DisplayGroup = "Ayıkla ve maskele"
        Case Else: DisplayGroup = g
    End Select
End Function

' Görünür komut içeren gruplar birleşmiş halde: "Ad|i,j,k"
Public Function MergedGroups() As Variant
    Dim gr As Variant, items As Variant, k As Long, g As Variant, vis As Variant, i As Long, names() As String, lists() As String, n As Long, j As Long, nm As String, idx As Long, out() As String
    gr = MenuGroups()
    items = CommandList()
    ReDim names(1 To UBound(gr) + 1)
    ReDim lists(1 To UBound(gr) + 1)
    For k = 0 To UBound(gr)
        g = Split(gr(k), "|")
        vis = VisibleInRange(items, CLng(g(1)), CLng(g(2)))
        If vis(0) > 0 Then
            nm = DisplayGroup(CStr(g(0)))
            idx = 0
            For j = 1 To n
                If names(j) = nm Then idx = j
            Next j
            If idx = 0 Then
                n = n + 1
                idx = n
                names(idx) = nm
            End If
            For i = 1 To vis(0)
                lists(idx) = lists(idx) & IIf(Len(lists(idx)) > 0, ",", "") & vis(i)
            Next i
        End If
    Next k
    ReDim out(0 To n - 1)
    For j = 1 To n
        out(j - 1) = names(j) & "|" & lists(j)
    Next j
    MergedGroups = out
End Function


' Başka eklentilerde ya da günlük dilde kullanılan adlar: aramada bunlarla da bulunur
Public Function CmdAlias(ByVal id As String) As String
    Select Case id
        Case "F_Link": CmdAlias = "url ayıkla web adresi bağlantı"
        Case "F_Soldan": CmdAlias = "soldan al baştan karakter"
        Case "F_Sagdan": CmdAlias = "sağdan al sondan karakter"
        Case "F_Parcaal": CmdAlias = "ortadan al parça al"
        Case "F_Arasi": CmdAlias = "arasından ayıkla iki işaret arası"
        Case "F_DuzgunTr", "F_Yazim": CmdAlias = "ilk harfleri büyük kelime başı büyük"
        Case "F_Temizle", "X_KirpYerinde", "F_Kirp": CmdAlias = "kırp temizle boşluk sil"
        Case "X_SayiyaYerinde": CmdAlias = "tek tırnaklı sayılar metin sayı çevir"
        Case "F_YinelenenSay": CmdAlias = "tekrar sayısı ekle kaç kez"
        Case "F_EsitMi": CmdAlias = "satır satır karşılaştır aynı mı"
        Case "X_PivotAc": CmdAlias = "kolonları satıra çevir sütunları satıra unpivot"
        Case "X_SayfalaraBol": CmdAlias = "veriyi böl sayfalara ayır"
        Case "F_Caprazara", "F_Duseyara": CmdAlias = "lookup getir çoklu arama"
        Case "X_TarihSec": CmdAlias = "tarih seç takvim"
        Case "X_YinelenenVurgula": CmdAlias = "tekrarları vurgula"
        Case "X_TurkceYerinde", "F_TurkceOnar": CmdAlias = "bozuk karakter düzelt"
        Case "X_AsagiDoldur": CmdAlias = "çöz ve doldur birleştirilmiş"
        Case "X_YoneticiOzeti": CmdAlias = "dashboard oluştur özet otomatik tasarla"
        Case "X_ToplamDenetle": CmdAlias = "genel toplam ara toplam yanlış tutmuyor kontrol denetle hata"
        Case "X_OzetPdf": CmdAlias = "pdf yazdır tek sayfa çıktı özet kaydet print"
        Case "X_OzetSatirlar": CmdAlias = "bu sayı nereden geldi kaynak satırlar süz detay drill"
        Case "X_SablondanKur": CmdAlias = "dashboard şablon hazır rapor"
    End Select
End Function
