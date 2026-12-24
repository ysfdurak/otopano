Attribute VB_Name = "Otoformul"
Option Explicit

' Otoformül: sık kullanılan Excel formüllerini fareyle seçimle yazar.
' Sonuç gerçek formüldür. Formüller İngilizce yazılır, Excel kendi dilinde gösterir (VLOOKUP -> DÜŞEYARA).
' Excel 2010 ve sonrası (Windows). Mevcut veriyi ezmez, yeni sütun açar.

Private Const MENU_TAG As String = "OtoformulMenu"

Private Type TableCtx
    ws As Object
    hdrRow As Long
    firstRow As Long
    lastRow As Long
    firstCol As Long
    lastCol As Long
    destCol As Long
    outWs As Object
    prefix As String
    identFirst As Boolean
End Type

Private Type MisItem
    KeyRaw As String
    ListRaw As String
    KeyIsNum As Boolean
    ListIsNum As Boolean
    Cnt As Long
    Reason As String
    Detail As String
    Safe As Boolean
    FixKey As Boolean
End Type

Private mOutMode As String
Private mLog() As String
Private mLogN As Long
Private mBuf As String
Private mStepCmd As String
Private mStepWrote As Boolean
Private mStepSheet As String
Private mStepActive As String
Private mStepExtra As String
Private mInMismatch As Boolean
Private mStepFix As Boolean
Private mReplay As Boolean
Private mQ() As String
Private mQN As Long
Private mQI As Long
Private mRepWs As Object
Private mRepAbort As Boolean
Private mRepNotes As String
Private mRepFix As Boolean
Private mFixN As Long
Private mFixCells() As Object
Private mFixOld() As Variant
Private mUndoSheet As Object
Private mUndoAddr As String
Private mUndoData As Variant

Public Function TX(ByVal s As String) As String
    ' Kaynak kod ASCII kalsın diye Türkçe harfler \uXXXX olarak saklanır.
    Dim p As Long, r As String
    p = InStr(s, "\u")
    If p = 0 Then
        TX = s
        Exit Function
    End If
    Do While p > 0
        r = r & Left$(s, p - 1) & ChrW$(CLng("&H" & Mid$(s, p + 2, 4)))
        s = Mid$(s, p + 6)
        p = InStr(s, "\u")
    Loop
    TX = r & s
End Function

' ---------- Soru pencereleri ----------

Private Function AskCellUI(ByVal prompt As String) As Object
    ' Vazgeçilirse Nothing döner
    Dim r As Object
    On Error Resume Next
    Set r = Application.InputBox(prompt:=prompt, Title:="Otoformül", Type:=8)
    On Error GoTo 0
    If r Is Nothing Then Exit Function
    Set AskCellUI = r.Cells(1, 1)
End Function

Private Function AskTextUI(ByVal prompt As String, ByVal defaultText As String, ByRef answer As String) As Boolean
    Dim v As Variant
    ' Uzun listeler için VBA kutusu: 1024 karaktere kadar gösterir
    If Len(prompt) > 240 Then
        v = VBA.InputBox(Left$(prompt, 1020), "Otoformül", defaultText)
        If Len(v) = 0 Then Exit Function
    Else
        v = Application.InputBox(prompt:=prompt, Title:="Otoformül", Default:=defaultText, Type:=2)
        If VarType(v) = vbBoolean Then Exit Function
    End If
    answer = CStr(v)
    AskTextUI = True
End Function

Private Function AskYesUI(ByVal prompt As String) As Boolean
    AskYesUI = (MsgBox(prompt, vbYesNo + vbQuestion, "Otoformül") = vbYes)
End Function

' Sütun seçimi: kayıtta sütun adıyla yazılır, senaryoda sütun adıyla bulunur
Private Function PickCell(ByVal prompt As String) As Object
    Dim c As Object
    If mReplay Then
        Set PickCell = ReplayPick(prompt)
        Exit Function
    End If
    Set c = AskCellUI(prompt)
    If Not c Is Nothing Then LogLine "P" & vbTab & SheetToken(c) & vbTab & EncodeU(HeaderOfCell(c)) & vbTab & c.Address
    Set PickCell = c
End Function

' Belirli hücre seçimi (tek sonuç): adresle kaydedilir
Private Function PickExact(ByVal prompt As String) As Object
    Dim c As Object, it As Variant, ws As Object
    If mReplay Then
        it = NextItem("A")
        If mRepAbort Then Exit Function
        Set ws = FindSheet(CStr(it(1)))
        If ws Is Nothing Then Set ws = mRepWs
        Set PickExact = ws.Range(CStr(it(2)))
        Exit Function
    End If
    Set c = AskCellUI(prompt)
    If Not c Is Nothing Then LogLine "A" & vbTab & SheetToken(c) & vbTab & c.Address
    Set PickExact = c
End Function

Private Function AskText(ByVal prompt As String, ByVal defaultText As String, ByRef answer As String) As Boolean
    Dim it As Variant
    If mReplay Then
        it = NextItem("T")
        If mRepAbort Then Exit Function
        answer = TX(CStr(it(1)))
        ' Başkasından gelen senaryo hücreye keyfi formül yazamasın: yalnızca =C2 gibi başvuru
        If Left$(answer, 1) = "=" And Not IsSimpleRef(Mid$(answer, 2)) Then
            mRepNotes = mRepNotes & "Güvenlik nedeniyle atlandı: " & answer & vbCrLf
            mRepAbort = True
            Exit Function
        End If
        AskText = True
        Exit Function
    End If
    If AskTextUI(prompt, defaultText, answer) Then
        LogLine "T" & vbTab & EncodeU(answer)
        AskText = True
    End If
End Function

Public Function IsSimpleRef(ByVal s As String) As Boolean
    Dim i As Long, ch As String, seenDigit As Boolean, seenLetter As Boolean, t As String
    t = UCase$(Replace(s, "$", ""))
    If Len(t) < 2 Or Len(t) > 8 Then Exit Function
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch >= "A" And ch <= "Z" Then
            If seenDigit Then Exit Function
            seenLetter = True
        ElseIf ch >= "0" And ch <= "9" Then
            seenDigit = True
        Else
            Exit Function
        End If
    Next i
    IsSimpleRef = seenLetter And seenDigit
End Function

Private Function AskYes(ByVal prompt As String) As Boolean
    Dim it As Variant
    If mReplay Then
        it = NextItem("Y")
        If mRepAbort Then Exit Function
        AskYes = (CStr(it(1)) = "1")
        Exit Function
    End If
    AskYes = AskYesUI(prompt)
    LogLine "Y" & vbTab & IIf(AskYes, "1", "0")
End Function

Private Sub Say(ByVal prompt As String)
    If mReplay Then
        mRepNotes = mRepNotes & prompt & vbCrLf
    Else
        MsgBox prompt, vbInformation, "Otoformül"
    End If
End Sub

' ---------- Formül parçaları (Excel'e dokunmaz) ----------

Private Function IsDigitsOnly(ByVal s As String) As Boolean
    Dim i As Long, c As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If c < 48 Or c > 57 Then Exit Function
    Next i
    IsDigitsOnly = True
End Function

' Yazılan sayıyı formül biçimine çevirir (12,5 -> 12.5). Sayı değilse boş döner.
Public Function NumberLiteral(ByVal s As String) As String
    Dim t As String, neg As Boolean, pct As Boolean, c As Long, d As Long, whole As String, frac As String, p As Long
    t = Trim$(s)
    If Left$(t, 1) = "%" Then
        pct = True
        t = Mid$(t, 2)
    ElseIf Right$(t, 1) = "%" Then
        pct = True
        t = Left$(t, Len(t) - 1)
    End If
    If Left$(t, 1) = "-" Then
        neg = True
        t = Mid$(t, 2)
    End If
    If Len(t) = 0 Then Exit Function
    If Len(t) > 1 And Left$(t, 1) = "0" And IsDigitsOnly(t) Then Exit Function
    c = Len(t) - Len(Replace(t, ",", ""))
    d = Len(t) - Len(Replace(t, ".", ""))
    If c > 0 And d > 0 Then
        If InStrRev(t, ",") > InStrRev(t, ".") Then
            t = Replace(t, ".", "")
            t = Replace(t, ",", ".")
        Else
            t = Replace(t, ",", "")
        End If
    ElseIf c = 1 Then
        t = Replace(t, ",", ".")
    ElseIf c > 1 Then
        t = Replace(t, ",", "")
    ElseIf d > 1 Then
        t = Replace(t, ".", "")
    ElseIf d = 1 Then
        p = InStr(t, ".")
        If Len(t) - p = 3 And p >= 2 And p <= 4 And Left$(t, 1) <> "0" Then t = Replace(t, ".", "")
    End If
    p = InStr(t, ".")
    If p > 0 Then
        whole = Left$(t, p - 1)
        frac = Mid$(t, p + 1)
        If Len(whole) = 0 Then whole = "0"
        If Not IsDigitsOnly(whole) Or Not IsDigitsOnly(frac) Then Exit Function
    ElseIf Not IsDigitsOnly(t) Then
        Exit Function
    End If
    If neg Then t = "-" & t
    If pct Then t = t & "/100"
    NumberLiteral = t
End Function

' gg.aa.yyyy yazıldıysa DATE(...) döner, değilse boş
Public Function DateLiteral(ByVal s As String) As String
    Dim p As Variant, t As String
    t = Replace(Replace(Trim$(s), "/", "."), "-", ".")
    p = Split(t, ".")
    If UBound(p) <> 2 Then Exit Function
    If Not (IsDigitsOnly(CStr(p(0))) And IsDigitsOnly(CStr(p(1))) And IsDigitsOnly(CStr(p(2)))) Then Exit Function
    If Len(p(0)) = 4 Then
        If CLng(p(1)) < 1 Or CLng(p(1)) > 12 Or CLng(p(2)) < 1 Or CLng(p(2)) > 31 Then Exit Function
        DateLiteral = "DATE(" & CLng(p(0)) & "," & CLng(p(1)) & "," & CLng(p(2)) & ")"
    ElseIf Len(p(2)) = 4 Then
        If CLng(p(1)) < 1 Or CLng(p(1)) > 12 Or CLng(p(0)) < 1 Or CLng(p(0)) > 31 Then Exit Function
        DateLiteral = "DATE(" & CLng(p(2)) & "," & CLng(p(1)) & "," & CLng(p(0)) & ")"
    End If
End Function

Public Function QuoteText(ByVal s As String) As String
    QuoteText = """" & Replace(s, """", """""") & """"
End Function

' Kullanıcının yazdığını formül parçasına çevirir: =B2 başvuru, sayı, tarih veya metin
Public Function Lit(ByVal s As String) As String
    Dim n As String
    If Left$(s, 1) = "=" And Len(s) > 1 Then
        Lit = Mid$(s, 2)
        Exit Function
    End If
    n = DateLiteral(s)
    If Len(n) > 0 Then
        Lit = n
        Exit Function
    End If
    n = NumberLiteral(s)
    If Len(n) > 0 Then
        Lit = n
        Exit Function
    End If
    Lit = QuoteText(s)
End Function

' ETOPLA ölçütü: sayı veya aynen metin (>100, Ege* gibi)
Public Function CriteriaLit(ByVal s As String) As String
    Dim n As String
    If Left$(s, 1) = "=" And Len(s) > 1 Then
        CriteriaLit = Mid$(s, 2)
        Exit Function
    End If
    n = DateLiteral(s)
    If Len(n) > 0 Then
        CriteriaLit = n
        Exit Function
    End If
    n = NumberLiteral(s)
    If Len(n) > 0 Then
        CriteriaLit = n
    Else
        CriteriaLit = QuoteText(s)
    End If
End Function

Public Function CondText(ByVal ref As String, ByVal op As Long, ByVal raw As String) As String
    Select Case op
        Case 1: CondText = ref & "=" & Lit(raw)
        Case 2: CondText = ref & "<>" & Lit(raw)
        Case 3: CondText = ref & ">" & Lit(raw)
        Case 4: CondText = ref & ">=" & Lit(raw)
        Case 5: CondText = ref & "<" & Lit(raw)
        Case 6: CondText = ref & "<=" & Lit(raw)
        Case 7: CondText = "ISNUMBER(SEARCH(" & Lit(raw) & "," & ref & "))"
        Case 8: CondText = ref & "="""""
        Case 9: CondText = ref & "<>"""""
    End Select
End Function

Public Function FLookup(ByVal key As String, ByVal tableRef As String, ByVal idx As Long, ByVal fallback As String) As String
    Dim f As String
    f = "VLOOKUP(" & key & "," & tableRef & "," & idx & ",FALSE)"
    If Len(fallback) > 0 Then f = "IFERROR(" & f & "," & Lit(fallback) & ")"
    FLookup = "=" & f
End Function

Public Function FIndexMatch(ByVal key As String, ByVal keyRef As String, ByVal retRef As String, ByVal fallback As String) As String
    Dim f As String
    f = "INDEX(" & retRef & ",MATCH(" & key & "," & keyRef & ",0))"
    If Len(fallback) > 0 Then f = "IFERROR(" & f & "," & Lit(fallback) & ")"
    FIndexMatch = "=" & f
End Function

Public Function WrapIfError(ByVal formula As String, ByVal fallback As String) As String
    If Left$(UCase$(formula), 9) = "=IFERROR(" Then
        WrapIfError = formula
    Else
        WrapIfError = "=IFERROR(" & Mid$(formula, 2) & "," & Lit(fallback) & ")"
    End If
End Function

' ---------- Tablo tanıma ----------

Private Function GetTable(ByRef t As TableCtx) As Boolean
    Dim region As Object, c As Long, nText As Long, nFill As Long, nRowsNow As Long, v As Variant, nNext As Long
    If TypeName(Application.ActiveSheet) <> "Worksheet" Then
        Say "Önce bir çalışma sayfası aç."
        Exit Function
    End If
    If Right$(Application.ActiveSheet.Name, 6) = " hesap" Then
        Say "Bu bir hesap sayfası. Önce ana tablonun bulunduğu sayfaya dön."
        Exit Function
    End If
    Set region = Application.ActiveCell.CurrentRegion
    If Application.WorksheetFunction.CountA(region) = 0 Then
        ' Boş bir hücredeyse sayfadaki tabloya kendisi gider
        If Application.WorksheetFunction.CountA(Application.ActiveSheet.UsedRange) = 0 Then
            Say "Bu sayfada veri yok. Önce tablonun bulunduğu sayfayı aç."
            Exit Function
        End If
        Dim firstHit As Object
        For Each firstHit In Application.ActiveSheet.UsedRange.Cells
            If Not IsEmpty(firstHit.Value) Then Exit For
        Next firstHit
        firstHit.Select
        Set region = firstHit.CurrentRegion
    End If
    nRowsNow = region.Rows.Count
    Set t.ws = Application.ActiveSheet
    t.firstCol = region.Column
    t.lastCol = region.Column + region.Columns.Count - 1
    t.lastRow = region.Row + nRowsNow - 1
    For c = 1 To region.Columns.Count
        v = region.Cells(1, c).Value
        If Not IsError(v) Then
            If Not IsEmpty(v) Then
                nFill = nFill + 1
                If VarType(v) = vbString Then nText = nText + 1
            End If
        End If
    Next c
    If nFill > 0 And nText >= nFill * 0.6 And nRowsNow > 1 Then
        t.hdrRow = region.Row
        t.firstRow = region.Row + 1
    Else
        t.hdrRow = 0
        t.firstRow = region.Row
    End If
    c = t.lastCol + 1
    Do
        nNext = Application.WorksheetFunction.CountA(t.ws.Range(t.ws.Cells(region.Row, c), t.ws.Cells(t.lastRow, c)))
        If nNext = 0 Then Exit Do
        c = c + 1
    Loop
    t.destCol = c
    Set t.outWs = t.ws
    t.prefix = ""
    t.identFirst = False
    If mOutMode = "sheet" Then PrepareOutSheet t, region
    GetTable = True
End Function

' Ayrı sayfa: ana tabloyla aynı satır numaraları, A sütununda satır etiketi
Private Sub PrepareOutSheet(ByRef t As TableCtx, ByVal region As Object)
    Dim nm As String, sh As Object, top As Long, c As Long
    nm = OutSheetName(t.ws.Name)
    Set sh = FindInBook(t.ws, nm)
    If sh Is Nothing Then
        Set sh = t.ws.Parent.Worksheets.Add(After:=t.ws)
        sh.Name = nm
        t.ws.Activate
    End If
    Set t.outWs = sh
    t.prefix = "'" & Replace(t.ws.Name, "'", "''") & "'!"
    If t.hdrRow > 0 Then top = t.hdrRow Else top = t.firstRow
    c = 1
    Do While Len(CStr(sh.Cells(top, c).Formula)) > 0
        c = c + 1
    Loop
    t.destCol = c
    If c = 1 Then
        t.identFirst = True
        t.destCol = 2
        If t.hdrRow > 0 Then sh.Cells(t.hdrRow, 1).Value = CStr(t.ws.Cells(t.hdrRow, t.firstCol).Text)
        With sh.Range(sh.Cells(t.firstRow, 1), sh.Cells(t.lastRow, 1))
            .Cells(1, 1).Formula = "=" & t.prefix & "$" & ColLetters(t.firstCol) & t.firstRow
            If .Cells.Count > 1 Then .FillDown
        End With
    End If
End Sub

Private Function OutSheetName(ByVal baseName As String) As String
    OutSheetName = Left$(baseName, 24) & " hesap"
End Function

Private Function FindInBook(ByVal anySheet As Object, ByVal nm As String) As Object
    Dim w As Object
    For Each w In anySheet.Parent.Worksheets
        If StrComp(w.Name, nm, vbTextCompare) = 0 Then
            Set FindInBook = w
            Exit Function
        End If
    Next w
End Function

' Aynı satırdaki hücre başvurusu: $B2. 10000 üstü sütunlar hesap sayfasındadır.
Private Function RowRef(ByRef t As TableCtx, ByVal col As Long) As String
    If col > 10000 Then
        RowRef = "$" & ColLetters(col - 10000) & t.firstRow
    Else
        RowRef = t.prefix & "$" & ColLetters(col) & t.firstRow
    End If
End Function

Public Function ColLetters(ByVal col As Long) As String
    Dim n As Long, r As String
    n = col
    Do While n > 0
        r = Chr$(65 + (n - 1) Mod 26) & r
        n = (n - 1) \ 26
    Loop
    ColLetters = r
End Function

Private Function Qualified(ByVal rng As Object, ByVal home As Object) As String
    If rng.Worksheet.Name = home.Name And rng.Worksheet.Parent.Name = home.Parent.Name Then
        Qualified = rng.Address
    ElseIf rng.Worksheet.Parent.Name = home.Parent.Name Then
        Qualified = "'" & Replace(rng.Worksheet.Name, "'", "''") & "'!" & rng.Address
    Else
        Qualified = rng.Address(External:=True)
    End If
End Function

' Sütunun tamamı tek tablodan oluşuyorsa tüm sütun kullanılır; yeni satırlar otomatik girer
Private Function ColumnIsClean(ByVal cell As Object) As Boolean
    Dim ws As Object, region As Object, inside As Double, total As Double
    Set ws = cell.Worksheet
    Set region = cell.CurrentRegion
    total = Application.WorksheetFunction.CountA(ws.Columns(cell.Column))
    inside = Application.WorksheetFunction.CountA(ws.Range(ws.Cells(region.Row, cell.Column), ws.Cells(region.Row + region.Rows.Count - 1, cell.Column)))
    ColumnIsClean = (total = inside)
End Function

' Başlık hariç veri aralığının satırları
Private Sub DataRows(ByVal cell As Object, ByRef r1 As Long, ByRef r2 As Long)
    Dim region As Object
    Set region = cell.CurrentRegion
    r1 = region.Row
    r2 = region.Row + region.Rows.Count - 1
    If VarType(region.Cells(1, cell.Column - region.Column + 1).Value) = vbString And r2 > r1 Then r1 = r1 + 1
End Sub

Private Function SpanRef(ByVal ws As Object, ByVal c1 As Long, ByVal c2 As Long, ByVal whole As Boolean, ByVal r1 As Long, ByVal r2 As Long, ByVal home As Object) As String
    If whole Then
        SpanRef = Qualified(ws.Range(ws.Columns(c1), ws.Columns(c2)), home)
    Else
        SpanRef = Qualified(ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2)), home)
    End If
End Function

' ---------- Yazma ve geri alma ----------

Private Sub SaveUndo(ByVal rng As Object)
    mFixN = 0
    mStepWrote = True
    Set mUndoSheet = rng.Worksheet
    mUndoAddr = rng.Address
    mUndoData = rng.Formula
    On Error Resume Next
    Application.OnUndo "Otoformül işlemini geri al", "'" & ThisWorkbook.Name & "'!Otoformul_GeriAl"
    On Error GoTo 0
End Sub

Public Sub Otoformul_GeriAl()
    Dim i As Long
    If mFixN > 0 Then
        On Error Resume Next
        For i = mFixN To 1 Step -1
            mFixCells(i).Formula = mFixOld(i)
        Next i
        mFixN = 0
        On Error GoTo 0
        Exit Sub
    End If
    If mUndoSheet Is Nothing Then Exit Sub
    On Error Resume Next
    mUndoSheet.Range(mUndoAddr).Formula = mUndoData
    Set mUndoSheet = Nothing
    On Error GoTo 0
End Sub

Private Function UniqueHeader(ByRef t As TableCtx, ByVal wanted As String) As String
    Dim c As Long, cand As String, k As Long, clash As Boolean
    cand = wanted
    k = 1
    If t.hdrRow = 0 Then
        UniqueHeader = cand
        Exit Function
    End If
    Do
        clash = False
        For c = 1 To t.destCol - 1
            If StrComp(CStr(t.outWs.Cells(t.hdrRow, c).Text), cand, vbTextCompare) = 0 Then
                clash = True
                Exit For
            End If
        Next c
        If Not clash Then Exit Do
        k = k + 1
        cand = wanted & " " & k
    Loop
    UniqueHeader = cand
End Function

' Yeni sütun açar, formülü tüm satırlara yazar, kaç satırda hata çıktığını döndürür
Private Function NewColumn(ByRef t As TableCtx, ByVal header As String, ByVal formula As String, ByVal numFmt As String, ByRef target As Object) As Long
    Dim top As Long, whole As Object, cellH As Object, v As Variant, r As Long, errs As Long
    If t.hdrRow > 0 Then top = t.hdrRow Else top = t.firstRow
    Set whole = t.outWs.Range(t.outWs.Cells(top, t.destCol), t.outWs.Cells(t.lastRow, t.destCol))
    SaveUndo whole
    If t.hdrRow > 0 Then
        Set cellH = t.outWs.Cells(t.hdrRow, t.destCol)
        cellH.Value = UniqueHeader(t, header)
        On Error Resume Next
        cellH.Font.Bold = t.ws.Cells(t.hdrRow, t.lastCol).Font.Bold
        cellH.Interior.Color = t.ws.Cells(t.hdrRow, t.lastCol).Interior.Color
        cellH.Font.Color = t.ws.Cells(t.hdrRow, t.lastCol).Font.Color
        On Error GoTo 0
    End If
    Set target = t.outWs.Range(t.outWs.Cells(t.firstRow, t.destCol), t.outWs.Cells(t.lastRow, t.destCol))
    target.Cells(1, 1).Formula = formula
    If target.Cells.Count > 1 Then target.FillDown
    If Len(numFmt) > 0 Then target.NumberFormat = numFmt
    On Error Resume Next
    t.outWs.Columns(t.destCol).AutoFit
    If t.identFirst Then t.outWs.Columns(1).AutoFit
    Application.Calculate
    If t.outWs.Name = t.ws.Name Then target.Select
    On Error GoTo 0
    errs = CountErrors(target)
    NewColumn = errs
End Function

Private Function CountErrors(ByVal rng As Object) As Long
    Dim v As Variant, r As Long
    If rng.Cells.Count = 1 Then
        If IsError(rng.Value) Then CountErrors = 1
        Exit Function
    End If
    v = rng.Value
    For r = 1 To UBound(v, 1)
        If IsError(v(r, 1)) Then CountErrors = CountErrors + 1
    Next r
End Function

Private Sub Finish(ByVal errs As Long, ByVal header As String)
    On Error Resume Next
    Application.StatusBar = "Otoformül: " & header & " yazıldı. Geri almak için Ctrl+Z."
    On Error GoTo 0
    If errs > 0 Then Say errs & " satırda hata çıktı. Sütundaki değerleri kontrol et. Ctrl+Z ile geri alabilirsin."
End Sub

Private Sub Oops()
    Dim m As String
    m = OopsText(Err.Number, Err.Description)
    Err.Clear
    MsgBox m, vbExclamation, "Otopano"
End Sub

' Excel'in ham (çoğu zaman İngilizce) hata iletisi yerine ne olduğunu ve ne yapılacağını söyler.
' Korumalı sayfa en sık neden: Excel ileti metni dile göre değiştiği için önce sayfanın kendisine bakılır.
Private Function OopsText(ByVal num As Long, ByVal desc As String) As String
    Dim prot As Boolean
    On Error Resume Next
    prot = ActiveSheet.ProtectContents
    On Error GoTo 0
    If prot Or InStr(1, desc, "protect", vbTextCompare) > 0 Or InStr(1, desc, "korumal", vbTextCompare) > 0 Then
        OopsText = T2("Bu sayfa korumalı olduğu için değiştirilemedi." & vbCrLf & "Otopano'nun özet sayfasıysa veri sayfasına geçip yeniden dene. Kendi sayfansa Gözden Geçir > Sayfa Korumasını Kaldır ile korumayı kaldırıp yeniden dene.", "This sheet is protected, so it could not be changed." & vbCrLf & "If it is an Otopano summary sheet, go to the data sheet and try again. If it is your own sheet, use Review > Unprotect Sheet and try again.")
    Else
        OopsText = T2("İşlem yapılamadı. Birleştirilmiş hücreler, filtre ya da bozuk bir hücre olabilir.", "The action could not be completed. There may be merged cells, a filter or a broken cell.") & vbCrLf & T2("Excel'in iletisi: ", "Excel's message: ") & desc & " (" & num & ")"
    End If
End Function

Private Function HeaderOf(ByRef t As TableCtx, ByVal col As Long) As String
    If col > 10000 Then
        If t.hdrRow > 0 Then HeaderOf = CStr(t.outWs.Cells(t.hdrRow, col - 10000).Text)
        If Len(HeaderOf) = 0 Then HeaderOf = ColLetters(col - 10000) & " sütunu"
        Exit Function
    End If
    If t.hdrRow > 0 Then HeaderOf = CStr(t.ws.Cells(t.hdrRow, col).Text)
    If Len(HeaderOf) = 0 Then HeaderOf = ColLetters(col) & " sütunu"
End Function

' ---------- Tek sütundan formül: aktif hücrenin sütunu kullanılır ----------

' {x} yerine aynı satırdaki hücre gelir, {col} yerine sütunun sabit aralığı
Private Sub ColumnFormula(ByVal tpl As String, ByVal headerFmt As String, ByVal numFmt As String)
    Dim t As TableCtx, col As Long, f As String, target As Object, h As String, errs As Long, colRange As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    colRange = t.prefix & "$" & ColLetters(col) & "$" & t.firstRow & ":$" & ColLetters(col) & "$" & t.lastRow
    f = "=" & Replace(Replace(tpl, "{x}", RowRef(t, col)), "{col}", colRange)
    h = Replace(LX(headerFmt), "{h}", HeaderOf(t, col))
    errs = NewColumn(t, h, f, numFmt, target)
    Finish errs, h
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_Kirp()
    ColumnFormula "TRIM({x})", "{h} (temiz)", ""
End Sub
Public Sub F_Buyuk()
    ColumnFormula "UPPER({x})", "{h} (BÜYÜK)", ""
End Sub
Public Sub F_Kucuk()
    ColumnFormula "LOWER({x})", "{h} (küçük)", ""
End Sub
Public Sub F_Yazim()
    ColumnFormula "PROPER({x})", "{h} (düzgün)", ""
End Sub
Public Sub F_Uzunluk()
    ColumnFormula "LEN({x})", "{h} uzunluk", "0"
End Sub
Public Sub F_SayiyaCevir()
    ColumnFormula "VALUE(TRIM({x}))", "{h} (sayı)", ""
End Sub
Public Sub F_Yil()
    ColumnFormula "YEAR({x})", "{h} yıl", "0"
End Sub
Public Sub F_Ay()
    ColumnFormula "MONTH({x})", "{h} ay", "0"
End Sub
Public Sub F_Gun()
    ColumnFormula "DAY({x})", "{h} gün", "0"
End Sub
Public Sub F_BugunFark()
    ColumnFormula "TODAY()-{x}", "{h} üzerinden geçen gün", "0"
End Sub
Public Sub F_Pay()
    ColumnFormula "{x}/SUM({col})", "{h} payı", "0.0%"
End Sub
Public Sub F_Sira()
    ColumnFormula "RANK({x},{col},0)", "{h} sırası", "0"
End Sub

Public Sub F_YurumeToplam()
    Dim t As TableCtx, col As Long, f As String, target As Object, h As String, L As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    L = ColLetters(col)
    f = "=SUM(" & t.prefix & "$" & L & "$" & t.firstRow & ":$" & L & t.firstRow & ")"
    h = HeaderOf(t, col) & " birikimli"
    Finish NewColumn(t, h, f, "", target), h
    Exit Sub
Fail:
    Oops
End Sub

Private Sub ColumnWithNumber(ByVal tpl As String, ByVal prompt As String, ByVal defaultN As String, ByVal headerFmt As String)
    Dim n As String
    If Not AskText(prompt, defaultN, n) Then Exit Sub
    If Not IsDigitsOnly(n) Then
        Say "Bir tam sayı yaz."
        Exit Sub
    End If
    ColumnFormula Replace(tpl, "{n}", n), Replace(LX(headerFmt), "{n}", n), ""
End Sub

Public Sub F_Yuvarla()
    ColumnWithNumber "ROUND({x},{n})", "Virgülden sonra kaç basamak?", "2", "{h} (yuvarlanmış)"
End Sub
Public Sub F_Soldan()
    ColumnWithNumber "LEFT({x},{n})", "Soldan kaç karakter?", "3", "{h} ilk {n}"
End Sub
Public Sub F_Sagdan()
    ColumnWithNumber "RIGHT({x},{n})", "Sağdan kaç karakter?", "3", "{h} son {n}"
End Sub

Public Sub F_Parcaal()
    Dim s As String, n As String
    If Not AskText("Kaçıncı karakterden başlasın?", "1", s) Then Exit Sub
    If Not AskText("Kaç karakter alınsın?", "3", n) Then Exit Sub
    If Not IsDigitsOnly(s) Or Not IsDigitsOnly(n) Then
        Say "Tam sayı yaz."
        Exit Sub
    End If
    ColumnFormula "MID({x}," & s & "," & n & ")", "{h} parça", ""
End Sub

' ---------- İki sütunlu formüller ----------

Private Function PickSameSheet(ByRef t As TableCtx, ByVal prompt As String, ByRef col As Long) As Boolean
    Dim c As Object
    Set c = PickCell(prompt)
    If c Is Nothing Then Exit Function
    If c.Worksheet.Name = t.outWs.Name And t.outWs.Name <> t.ws.Name Then
        col = 10000 + c.Column
    ElseIf c.Worksheet.Name <> t.ws.Name Then
        Say "Bu sütun aynı tabloda olmalı."
        Exit Function
    Else
        col = c.Column
    End If
    PickSameSheet = True
End Function

Public Sub F_YuzdeDegisim()
    Dim t As TableCtx, cNew As Long, cOld As Long, target As Object, f As String, h As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    cNew = Application.ActiveCell.Column
    If Not PickSameSheet(t, HeaderOf(t, cNew) & " yeni değer kabul edildi. Eski değerin sütunundan bir hücre seç.", cOld) Then Exit Sub
    f = "=IF(" & RowRef(t, cOld) & "=0,""""," & RowRef(t, cNew) & "/" & RowRef(t, cOld) & "-1)"
    h = HeaderOf(t, cNew) & " değişim"
    Finish NewColumn(t, h, f, "0.0%", target), h
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_TarihFarki()
    Dim t As TableCtx, c1 As Long, c2 As Long, target As Object, f As String, h As String, unitNo As String, u As String, uName As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c1 = Application.ActiveCell.Column
    If Not PickSameSheet(t, HeaderOf(t, c1) & " başlangıç kabul edildi. Bitiş tarihi sütunundan bir hücre seç.", c2) Then Exit Sub
    If Not AskText("Sonuç neyle verilsin?" & vbCrLf & "1 = Gün" & vbCrLf & "2 = Ay" & vbCrLf & "3 = Yıl", "1", unitNo) Then Exit Sub
    Select Case unitNo
        Case "2"
            u = "m"
            uName = "ay"
        Case "3"
            u = "y"
            uName = "yıl"
        Case Else
            u = "d"
            uName = "gün"
    End Select
    f = "=DATEDIF(" & RowRef(t, c1) & "," & RowRef(t, c2) & ",""" & u & """)"
    h = "Fark (" & uName & ")"
    Finish NewColumn(t, h, f, "0", target), h
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_Birlestir()
    Dim t As TableCtx, col As Long, sep As String, f As String, h As String, target As Object, parts As Long, more As Boolean
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    f = RowRef(t, col)
    h = HeaderOf(t, col)
    If Not AskText("Değerlerin arasına ne konsun? Boşluk için boşluk yaz, hiçbir şey istemezsen sil.", " ", sep) Then Exit Sub
    more = True
    Do While more
        If Not PickSameSheet(t, "Eklenecek sütundan bir hücre seç.", col) Then Exit Do
        If Len(sep) > 0 Then f = f & "&" & QuoteText(sep)
        f = f & "&" & RowRef(t, col)
        h = h & " + " & HeaderOf(t, col)
        parts = parts + 1
        more = AskYes("Bir sütun daha eklensin mi?")
    Loop
    If parts = 0 Then Exit Sub
    Finish NewColumn(t, h, "=" & f, "", target), h
    Exit Sub
Fail:
    Oops
End Sub

' ---------- EĞER ----------

Private Function AskCondition(ByRef t As TableCtx, ByVal col As Long, ByRef result As String) As Boolean
    Dim opText As String, raw As String, op As Long
    If Not AskText(HeaderOf(t, col) & " için koşul:" & vbCrLf & "1 = Eşittir" & vbCrLf & "2 = Eşit değil" & vbCrLf & "3 = Büyüktür" & vbCrLf & "4 = Büyük veya eşit" & vbCrLf & "5 = Küçüktür" & vbCrLf & "6 = Küçük veya eşit" & vbCrLf & "7 = İçerir" & vbCrLf & "8 = Boş" & vbCrLf & "9 = Dolu", "3", opText) Then Exit Function
    If Not IsDigitsOnly(opText) Then
        Say "1 ile 9 arasında bir sayı yaz."
        Exit Function
    End If
    op = CLng(opText)
    If op < 1 Or op > 9 Then
        Say "1 ile 9 arasında bir sayı yaz."
        Exit Function
    End If
    If op <= 7 Then
        If Not AskText("Hangi değerle karşılaştırılsın?" & vbCrLf & "Sayı, metin veya =C2 gibi hücre yazabilirsin.", "", raw) Then Exit Function
    End If
    result = CondText(RowRef(t, col), op, raw)
    AskCondition = True
End Function

Public Sub F_Eger()
    Dim t As TableCtx, col As Long, c1 As String, c2 As String, linkFn As String, ans As String, yesText As String, noText As String, h As String, f As String, target As Object
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    If Not AskCondition(t, col, c1) Then Exit Sub
    If AskYes("İkinci bir koşul eklensin mi?") Then
        If Not PickSameSheet(t, "İkinci koşulun sütunundan bir hücre seç.", col) Then Exit Sub
        If Not AskCondition(t, col, c2) Then Exit Sub
        If Not AskText("Koşullar nasıl bağlansın?" & vbCrLf & "1 = İkisi de doğru olsun (VE)" & vbCrLf & "2 = Biri doğru olsun yeter (YADA)", "1", ans) Then Exit Sub
        If ans = "2" Then linkFn = "OR" Else linkFn = "AND"
        c1 = linkFn & "(" & c1 & "," & c2 & ")"
    End If
    If Not AskText("Koşul doğruysa ne yazsın?", "Evet", yesText) Then Exit Sub
    If Not AskText("Koşul yanlışsa ne yazsın?", "Hayır", noText) Then Exit Sub
    If Not AskText("Yeni sütunun adı?", "Sonuç", h) Then Exit Sub
    f = "=IF(" & c1 & "," & Lit(yesText) & "," & Lit(noText) & ")"
    Finish NewColumn(t, h, f, "", target), h
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_EgerHata()
    Dim fb As String, rng As Object, c As Object, n As Long
    On Error GoTo Fail
    If TypeName(Application.Selection) <> "Range" Then Exit Sub
    Set rng = Application.Selection
    If Not AskText("Hata çıkan yerde ne yazsın? Boş bırakırsan boş görünür.", "", fb) Then Exit Sub
    If Len(fb) = 0 Then fb = "=" & """"""
    SaveUndo rng
    For Each c In rng.Cells
        If c.HasFormula Then
            c.Formula = WrapIfError(CStr(c.Formula), fb)
            n = n + 1
        End If
    Next c
    If n = 0 Then Say "Seçili hücrelerde formül yok."
    Exit Sub
Fail:
    Oops
End Sub

' ---------- DÜŞEYARA ----------

' Getirilen sütun tarihse yeni sütun da tarih biçimini alır; yoksa 45.823 gibi sayı görünür (24 Aralık 2026)
Public Function LookupFmt(ByVal ws As Object, ByVal col As Long, ByVal r1 As Long, ByVal r2 As Long) As String
    Dim r As Long, v As Variant
    For r = r1 To IIf(r2 > r1 + 49, r1 + 49, r2)
        v = ws.Cells(r, col).Value
        If Not IsError(v) Then
            If Not IsEmpty(v) Then
                If VarType(v) = vbDate Then LookupFmt = CStr(ws.Cells(r, col).NumberFormat)
                Exit Function
            End If
        End If
    Next r
End Function

Public Sub F_Duseyara()
    Dim t As TableCtx, keyCol As Long, cKey As Object, cRet As Object, fb As String, whole As Boolean, r1 As Long, r2 As Long, ws As Object
    Dim f As String, h As String, target As Object, errs As Long
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    keyCol = Application.ActiveCell.Column
    Set cKey = PickCell(HeaderOf(t, keyCol) & " aranacak. Bu değerin bulunduğu listede, eşleşen sütundan bir hücre seç. Başka sayfa da olabilir.")
    If cKey Is Nothing Then Exit Sub
    Set cRet = PickCell("Sonuç olarak getirilecek sütundan bir hücre seç.")
    If cRet Is Nothing Then Exit Sub
    If cRet.Worksheet.Name <> cKey.Worksheet.Name Or cRet.Worksheet.Parent.Name <> cKey.Worksheet.Parent.Name Then
        Say "İki sütun aynı listede olmalı."
        Exit Sub
    End If
    If Not AskText("Bulunamazsa ne yazsın? Boş bırakırsan #YOK görünür ve kaç satırın eşleşmediğini söylerim.", "", fb) Then Exit Sub
    Set ws = cKey.Worksheet
    whole = ColumnIsClean(cKey) And ColumnIsClean(cRet)
    DataRows cKey, r1, r2
    If cRet.Column >= cKey.Column Then
        f = FLookup(RowRef(t, keyCol), SpanRef(ws, cKey.Column, cRet.Column, whole, r1, r2, t.outWs), cRet.Column - cKey.Column + 1, fb)
    Else
        ' Sonuç sütunu solda: DÜŞEYARA bunu yapamaz, İNDİS+KAÇINCI yazılır
        f = FIndexMatch(RowRef(t, keyCol), SpanRef(ws, cKey.Column, cKey.Column, whole, r1, r2, t.outWs), SpanRef(ws, cRet.Column, cRet.Column, whole, r1, r2, t.outWs), fb)
    End If
    h = CStr(ws.Cells(cRet.CurrentRegion.Row, cRet.Column).Text)
    If Len(h) = 0 Then h = "Sonuç"
    errs = NewColumn(t, h, f, LookupFmt(ws, cRet.Column, r1, r2), target)
    MismatchFlow t.ws.Range(t.ws.Cells(t.firstRow, keyCol), t.ws.Cells(t.lastRow, keyCol)), ws.Range(ws.Cells(r1, cKey.Column), ws.Cells(r2, cKey.Column)), h
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_EslesmeKontrol()
    Dim t As TableCtx, keyCol As Long, cKey As Object, r1 As Long, r2 As Long, ws As Object
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    keyCol = Application.ActiveCell.Column
    Set cKey = PickCell(HeaderOf(t, keyCol) & " kontrol edilecek. Karşılaştırılacak listede, eşleşen sütundan bir hücre seç. Başka sayfa da olabilir.")
    If cKey Is Nothing Then Exit Sub
    Set ws = cKey.Worksheet
    DataRows cKey, r1, r2
    MismatchFlow t.ws.Range(t.ws.Cells(t.firstRow, keyCol), t.ws.Cells(t.lastRow, keyCol)), ws.Range(ws.Cells(r1, cKey.Column), ws.Cells(r2, cKey.Column)), ""
    Exit Sub
Fail:
    Oops
End Sub

' ---------- Eşleşmeme teşhisi (Excel'e dokunmaz) ----------

Public Function CleanInvisible(ByVal s As String) As String
    Dim r As String, codes As Variant, i As Long
    r = s
    codes = Array(160, 8239, 8201, 8194, 8195, 8203, 8204, 8205, 65279, 9, 10, 13)
    For i = 0 To UBound(codes)
        r = Replace(r, ChrW$(codes(i)), " ")
    Next i
    r = Trim$(r)
    Do While InStr(r, "  ") > 0
        r = Replace(r, "  ", " ")
    Loop
    CleanInvisible = r
End Function

Public Function FoldTr(ByVal s As String) As String
    Dim r As String
    r = CleanInvisible(s)
    r = Replace(r, ChrW$(304), "i")
    r = Replace(r, ChrW$(305), "i")
    r = Replace(r, ChrW$(350), "s")
    r = Replace(r, ChrW$(351), "s")
    r = Replace(r, ChrW$(286), "g")
    r = Replace(r, ChrW$(287), "g")
    r = Replace(r, ChrW$(220), "u")
    r = Replace(r, ChrW$(252), "u")
    r = Replace(r, ChrW$(214), "o")
    r = Replace(r, ChrW$(246), "o")
    r = Replace(r, ChrW$(199), "c")
    r = Replace(r, ChrW$(231), "c")
    r = Replace(r, ChrW$(775), "")
    FoldTr = LCase$(r)
End Function

Public Function AlnumOnly(ByVal s As String) As String
    Dim i As Long, ch As String, r As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr("abcdefghijklmnopqrstuvwxyz0123456789", ch) > 0 Then r = r & ch
    Next i
    AlnumOnly = r
End Function

Public Function DigitsIn(ByVal s As String) As String
    Dim i As Long, ch As String, r As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then r = r & ch
    Next i
    DigitsIn = r
End Function

' Harf ekleme, silme, değiştirme ve yan yana harf yer değiştirme sayısı
Public Function EditDistance(ByVal a As String, ByVal b As String, ByVal limit As Long) As Long
    Dim la As Long, lb As Long, i As Long, j As Long, cost As Long, best As Long, v As Long
    Dim d() As Long
    la = Len(a)
    lb = Len(b)
    If Abs(la - lb) > limit Then
        EditDistance = limit + 1
        Exit Function
    End If
    ReDim d(0 To la, 0 To lb)
    For i = 0 To la
        d(i, 0) = i
    Next i
    For j = 0 To lb
        d(0, j) = j
    Next j
    For i = 1 To la
        best = limit + 1
        For j = 1 To lb
            If Mid$(a, i, 1) = Mid$(b, j, 1) Then cost = 0 Else cost = 1
            v = d(i - 1, j) + 1
            If d(i, j - 1) + 1 < v Then v = d(i, j - 1) + 1
            If d(i - 1, j - 1) + cost < v Then v = d(i - 1, j - 1) + cost
            If i > 1 And j > 1 Then
                If Mid$(a, i, 1) = Mid$(b, j - 1, 1) And Mid$(a, i - 1, 1) = Mid$(b, j, 1) Then
                    If d(i - 2, j - 2) + 1 < v Then v = d(i - 2, j - 2) + 1
                End If
            End If
            d(i, j) = v
            If v < best Then best = v
        Next j
        If best > limit Then
            EditDistance = limit + 1
            Exit Function
        End If
    Next i
    EditDistance = d(la, lb)
End Function

Private Function TrScore(ByVal s As String) As Long
    Dim codes As Variant, i As Long, n As Long
    codes = Array(231, 287, 305, 246, 351, 252, 199, 286, 304, 214, 350, 220)
    For i = 0 To UBound(codes)
        If InStr(s, ChrW$(codes(i))) > 0 Then n = n + 1
    Next i
    TrScore = n * 2
    If s <> UCase$(s) And s <> LCase$(s) Then TrScore = TrScore + 1
End Function

Private Function SpaceProblem(ByVal s As String) As String
    Dim c As String
    c = CleanInvisible(s)
    If c = s Then Exit Function
    If Left$(s, 1) = " " And Right$(s, 1) = " " Then
        SpaceProblem = "başında ve sonunda boşluk var"
    ElseIf Right$(s, 1) = " " Then
        SpaceProblem = "sonunda boşluk var"
    ElseIf Left$(s, 1) = " " Then
        SpaceProblem = "başında boşluk var"
    ElseIf Replace(s, "  ", " ") <> s Then
        SpaceProblem = "içinde fazladan boşluk var"
    Else
        SpaceProblem = "görünmez karakter var"
    End If
End Function

Private Function CellPlain(ByVal v As Variant, ByRef isNum As Boolean) As String
    ' Boş veya hatalıysa "" döner
    isNum = False
    If IsError(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDate
            isNum = True
            CellPlain = CStr(CDbl(CDate(v)))
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            isNum = True
            CellPlain = CStr(CDbl(v))
        Case Else
            CellPlain = CStr(v)
    End Select
End Function

Private Function IndexGet(ByVal m As Object, ByVal k As String) As Long
    If Not mColl Then
        If m.Exists(k) Then IndexGet = m.Item(k)
    Else
        On Error Resume Next
        IndexGet = m.Item("k" & k)
        If Err.Number <> 0 Then IndexGet = 0
        Err.Clear
        On Error GoTo 0
    End If
End Function

Private Sub IndexPut(ByVal m As Object, ByVal k As String, ByVal v As Long)
    If IndexGet(m, k) > 0 Then Exit Sub
    If Not mColl Then
        m.Item(k) = v
    Else
        m.Add v, "k" & k
    End If
End Sub

Private Function ColumnArray(ByVal rng As Object) As Variant
    Dim one(1 To 1, 1 To 1) As Variant
    If rng.Cells.Count = 1 Then
        one(1, 1) = rng.Value
        ColumnArray = one
    Else
        ColumnArray = rng.Value
    End If
End Function

' Eşleşmeyen her farklı değer için neden ve öneri üretir, adedi döndürür
Private Function DiagnoseKeys(ByRef keys As Variant, ByRef list As Variant, ByRef items() As MisItem) As Long
    Dim nL As Long, lRaw() As String, lNum() As Boolean, lFold() As String, r As Long, s As String, isNum As Boolean, i As Long
    Dim mExact As Object, mClean As Object, mPlain As Object, mFold As Object, mAlnum As Object, seen As Object, idx As Long, n As Long, tagK As String, k As Long
    Dim cap As Long, c As String, f As String
    Set mExact = NewSet()
    Set mClean = NewSet()
    Set mPlain = NewSet()
    Set mFold = NewSet()
    Set mAlnum = NewSet()
    Set seen = NewSet()
    ReDim lRaw(1 To UBound(list, 1))
    ReDim lNum(1 To UBound(list, 1))
    ReDim lFold(1 To UBound(list, 1))
    For r = 1 To UBound(list, 1)
        s = CellPlain(list(r, 1), isNum)
        If Len(s) > 0 Then
            tagK = IIf(isNum, "n:", "s:") & LCase$(s)
            If IndexGet(mExact, tagK) = 0 Then
                nL = nL + 1
                lRaw(nL) = s
                lNum(nL) = isNum
                f = FoldTr(s)
                lFold(nL) = f
                IndexPut mExact, tagK, nL
                If Not isNum Then IndexPut mClean, LCase$(CleanInvisible(s)), nL
                IndexPut mPlain, IIf(isNum, "n:", "s:") & CleanInvisible(s), nL
                IndexPut mFold, f, nL
                If Len(AlnumOnly(f)) > 0 Then IndexPut mAlnum, AlnumOnly(f), nL
            End If
        End If
    Next r
    cap = 16
    ReDim items(1 To cap)
    For r = 1 To UBound(keys, 1)
        s = CellPlain(keys(r, 1), isNum)
        If Len(s) > 0 Then
            tagK = IIf(isNum, "n:", "s:") & LCase$(s)
            If IndexGet(mExact, tagK) = 0 Then
                k = IndexGet(seen, IIf(isNum, "n:", "s:") & s)
                If k > 0 Then
                    items(k).Cnt = items(k).Cnt + 1
                Else
                    n = n + 1
                    If n > cap Then
                        cap = cap * 2
                        ReDim Preserve items(1 To cap)
                    End If
                    IndexPut seen, IIf(isNum, "n:", "s:") & s, n
                    items(n).KeyRaw = s
                    items(n).KeyIsNum = isNum
                    items(n).Cnt = 1
                    ClassifyOne items(n), lRaw, lNum, lFold, nL, mClean, mPlain, mFold, mAlnum
                End If
            End If
        End If
    Next r
    DiagnoseKeys = n
End Function

Private Sub CopyItem(ByRef dst As MisItem, ByRef src As MisItem)
    dst.KeyRaw = src.KeyRaw
    dst.ListRaw = src.ListRaw
    dst.KeyIsNum = src.KeyIsNum
    dst.ListIsNum = src.ListIsNum
    dst.Cnt = src.Cnt
    dst.Reason = src.Reason
    dst.Detail = src.Detail
    dst.Safe = src.Safe
    dst.FixKey = src.FixKey
End Sub

Private Sub SetMatch(ByRef it As MisItem, ByVal idx As Long, ByRef lRaw() As String, ByRef lNum() As Boolean)
    it.ListRaw = lRaw(idx)
    it.ListIsNum = lNum(idx)
End Sub

Private Sub ClassifyOne(ByRef it As MisItem, ByRef lRaw() As String, ByRef lNum() As Boolean, ByRef lFold() As String, ByVal nL As Long, ByVal mClean As Object, ByVal mPlain As Object, ByVal mFold As Object, ByVal mAlnum As Object)
    Dim s As String, idx As Long, f As String, sp As String, i As Long, limit As Long, d As Long, best As Long, bestIdx As Long, ties As Long, fa As String, otherTag As String

    s = it.KeyRaw
    f = FoldTr(s)
    ' Sayı ile metin farkı
    otherTag = IIf(it.KeyIsNum, "s:", "n:") & CleanInvisible(s)
    idx = IndexGet(mPlain, otherTag)
    If idx > 0 Then
        SetMatch it, idx, lRaw, lNum
        it.Reason = "Sayı metin olarak kayıtlı"
        it.FixKey = Not it.KeyIsNum
        If it.FixKey Then
            it.Detail = "Bu tablodaki değer metin, listedeki sayı."
        Else
            it.Detail = "Listedeki değer metin, bu tablodaki sayı."
        End If
        it.Safe = True
        Exit Sub
    End If
    If it.KeyIsNum Then
        it.Reason = "Listede yok"
        it.FixKey = True
        it.Detail = "Yakın bir değer bulunamadı. Doğrusunu biliyorsan Yeni değer sütununa yaz."
        Exit Sub
    End If
    ' Boşluk veya görünmez karakter
    idx = IndexGet(mClean, LCase$(CleanInvisible(s)))
    If idx > 0 Then
        SetMatch it, idx, lRaw, lNum
        sp = SpaceProblem(s)
        it.Reason = "Boşluk veya görünmez karakter"
        it.Safe = True
        If Len(sp) > 0 Then
            it.FixKey = True
            it.Detail = "Bu tablodaki değerin " & sp & "."
        Else
            it.FixKey = False
            it.Detail = "Listedeki değerin " & SpaceProblem(it.ListRaw) & "."
        End If
        Exit Sub
    End If
    ' Türkçe karakter veya büyük/küçük harf
    idx = IndexGet(mFold, f)
    If idx > 0 Then
        SetMatch it, idx, lRaw, lNum
        it.Safe = True
        If UpperTr(CleanInvisible(s)) = UpperTr(CleanInvisible(it.ListRaw)) Then
            it.Reason = "Büyük/küçük harf farkı"
        Else
            it.Reason = "Türkçe karakter farkı"
        End If
        If TrScore(CleanInvisible(s)) > TrScore(CleanInvisible(it.ListRaw)) Then
            it.FixKey = False
            it.Detail = "Listedeki yazım eksik görünüyor: " & it.ListRaw
        Else
            it.FixKey = True
            it.Detail = "Bu tablodaki yazım eksik görünüyor: " & s
        End If
        Exit Sub
    End If
    ' Noktalama
    fa = AlnumOnly(f)
    If Len(fa) > 0 Then
        idx = IndexGet(mAlnum, fa)
        If idx > 0 Then
            SetMatch it, idx, lRaw, lNum
            it.Reason = "Noktalama farkı"
            it.Detail = "Harfler aynı, nokta veya işaretler farklı."
            it.FixKey = True
            it.Safe = True
            Exit Sub
        End If
    End If
    ' Olası yazım hatası: kısa kodlarda ve rakamı farklı değerlerde önerilmez
    If Len(fa) >= 4 Then
        If Len(fa) >= 8 Then limit = 2 Else limit = 1
        best = limit + 1
        For i = 1 To nL
            If Not lNum(i) Then
                d = EditDistance(fa, AlnumOnly(lFold(i)), limit)
                If d <= limit And DigitsIn(fa) = DigitsIn(AlnumOnly(lFold(i))) Then
                    If d < best Then
                        best = d
                        bestIdx = i
                        ties = 1
                    ElseIf d = best Then
                        ties = ties + 1
                    End If
                End If
            End If
        Next i
        If bestIdx > 0 Then
            SetMatch it, bestIdx, lRaw, lNum
            it.Reason = "Olası yazım hatası"
            it.FixKey = True
            it.Safe = False
            If ties > 1 Then
                it.Detail = "Birden fazla benzer değer var. Önerileni kontrol et."
            Else
                it.Detail = best & " harf farklı. Önerileni kontrol et."
            End If
            Exit Sub
        End If
    End If
    it.Reason = "Listede yok"
    it.FixKey = True
    it.Detail = "Yakın bir değer bulunamadı. Doğrusunu biliyorsan Yeni değer sütununa yaz."
End Sub

Private Function UpperTr(ByVal s As String) As String
    ' Windows dil ayarından bağımsız Türkçe büyük harf
    Dim r As String
    r = Replace(s, "i", ChrW$(304))
    r = Replace(r, ChrW$(305), "I")
    UpperTr = UCase$(r)
End Function

' ---------- Eşleşmeme akışı ----------

Private Function AskThree(ByVal prompt As String) As Long
    ' 1 = Evet, 2 = Hayır, 3 = İptal
    Select Case MsgBox(prompt, vbYesNoCancel + vbQuestion, "Otoformül")
        Case vbYes: AskThree = 1
        Case vbNo: AskThree = 2
        Case Else: AskThree = 3
    End Select
End Function

' Excel'in kendi eşleştirmesi bulduysa kalemi eler (büyük/küçük harf davranışı dile göre değişebilir)
Private Function ExcelFinds(ByRef it As MisItem, ByVal listRng As Object) As Boolean
    Dim v As Variant, q As Variant
    On Error GoTo NoEngine
    If it.KeyIsNum Then q = CDbl(it.KeyRaw) Else q = it.KeyRaw
    If Len(it.KeyRaw) > 200 Then Exit Function
    v = Application.Match(q, listRng, 0)
    ExcelFinds = Not IsError(v)
    Exit Function
NoEngine:
    Err.Clear
End Function

Private Function FixText(ByRef it As MisItem) As String
    If Not it.Safe And it.Reason = "Listede yok" Then Exit Function
    If it.FixKey Then
        FixText = "Bu tablodaki değer listedeki gibi yazılır"
    Else
        FixText = "Listedeki değer bu tablodaki gibi yazılır"
    End If
End Function

Private Sub MismatchFlow(ByVal keyRng As Object, ByVal listRng As Object, ByVal doneLabel As String)
    Dim keys As Variant, list As Variant, items() As MisItem, n As Long, i As Long, kept() As MisItem, m As Long, rowsBad As Long
    Dim nSafe As Long, nTypo As Long, nNone As Long, nListSide As Long, msg As String, ex As String, ans As Long, wsR As Object, sumSpace As Long, sumTr As Long, sumNum As Long, sumPunct As Long, nCase As Long, caseNote As String
    keys = ColumnArray(keyRng)
    list = ColumnArray(listRng)
    n = DiagnoseKeys(keys, list, items)
    If n > 0 Then
        ReDim kept(1 To n)
        For i = 1 To n
            If Not ExcelFinds(items(i), listRng) Then
                m = m + 1
                CopyItem kept(m), items(i)
            Else
                nCase = nCase + items(i).Cnt
            End If
        Next i
    End If
    ' Excel'in kendisinin eşleştirdiği (büyük/küçük harf farkı) satırlar listeden çıkar ama söylenir (tarayıcıdaki gibi)
    If nCase > 0 Then caseNote = nCase & " satır yalnız büyük/küçük harfle farklı; Excel bunları eşleştirir, başka sistemlerde (SQL, Python) eşleşmez."
    If m > 0 And mReplay Then
        For i = 1 To m
            rowsBad = rowsBad + kept(i).Cnt
        Next i
        If mRepFix Then
            Set wsR = WriteReport(kept, m, keyRng, listRng, True)
            ApplyFixes wsR, True
        Else
            mRepNotes = mRepNotes & rowsBad & " satır eşleşmedi. Eşleşme kontrolünü çalıştırabilirsin." & vbCrLf
        End If
        Exit Sub
    End If
    If m = 0 Then
        If mReplay Then Exit Sub
        If Len(doneLabel) > 0 Then
            Finish 0, doneLabel
        Else
            Say "Tüm değerler listede bulundu." & IIf(Len(caseNote) > 0, " " & caseNote, "")
        End If
        Exit Sub
    End If
    For i = 1 To m
        rowsBad = rowsBad + kept(i).Cnt
        If kept(i).Safe Then
            nSafe = nSafe + kept(i).Cnt
            If Not kept(i).FixKey Then nListSide = nListSide + 1
            Select Case kept(i).Reason
                Case "Boşluk veya görünmez karakter": sumSpace = sumSpace + kept(i).Cnt
                Case "Sayı metin olarak kayıtlı": sumNum = sumNum + kept(i).Cnt
                Case "Noktalama farkı": sumPunct = sumPunct + kept(i).Cnt
                Case Else: sumTr = sumTr + kept(i).Cnt
            End Select
        ElseIf kept(i).Reason = "Olası yazım hatası" Then
            nTypo = nTypo + kept(i).Cnt
        Else
            nNone = nNone + kept(i).Cnt
        End If
    Next i
    msg = rowsBad & " satır listede eşleşmedi:" & vbCrLf
    If sumSpace > 0 Then msg = msg & "- Boşluk veya görünmez karakter: " & sumSpace & vbCrLf
    If sumTr > 0 Then msg = msg & "- Türkçe karakter veya harf farkı: " & sumTr & vbCrLf
    If sumNum > 0 Then msg = msg & "- Metin olarak kayıtlı sayı: " & sumNum & vbCrLf
    If sumPunct > 0 Then msg = msg & "- Noktalama farkı: " & sumPunct & vbCrLf
    If nTypo > 0 Then msg = msg & "- Olası yazım hatası: " & nTypo & vbCrLf
    If nNone > 0 Then msg = msg & "- Listede gerçekten yok: " & nNone & vbCrLf
    For i = 1 To m
        If Len(FixText(kept(i))) > 0 Then
            ex = vbCrLf & "Örnek: [" & kept(i).KeyRaw & "] ve [" & kept(i).ListRaw & "]. " & kept(i).Detail & vbCrLf
            Exit For
        End If
    Next i
    msg = msg & ex & vbCrLf
    If Len(caseNote) > 0 Then msg = msg & caseNote & vbCrLf & vbCrLf
    If nSafe > 0 Then
        msg = msg & "Evet: Kesin olan " & nSafe & " satırlık farkı şimdi düzelt." & vbCrLf
        If nListSide > 0 Then msg = msg & "(" & nListSide & " değer listede değişir. Liste başka dosyadaysa o dosyayı sen kaydedersin.)" & vbCrLf
        msg = msg & "Hayır: Önce tek tek bakacağım, rapor sayfası aç." & vbCrLf & "İptal: Hiçbir şeyi değiştirme."
        ans = AskThree(msg)
    Else
        msg = msg & "Evet: Rapor sayfası aç, tek tek bakayım." & vbCrLf & "Hayır: Hiçbir şeyi değiştirme."
        If AskYesUI(msg) Then ans = 2 Else ans = 3
    End If
    If ans = 3 Then Exit Sub
    If ans = 1 Then mStepFix = True
    Set wsR = WriteReport(kept, m, keyRng, listRng, ans = 1)
    If ans = 1 Then
        ApplyFixes wsR, True
    Else
        wsR.Activate
        Say "Rapor sayfasında Düzelt sütununu Evet veya Hayır yap, gerekirse önerilen değeri değiştir. Sonra menüden Eşleşme düzeltmelerini uygula'yı seç."
    End If
End Sub

Private Sub PutCellRef(ByVal ws As Object, ByVal rowN As Long, ByVal rng As Object)
    ws.Cells(rowN, 2).NumberFormat = "@"
    ws.Cells(rowN, 3).NumberFormat = "@"
    ws.Cells(rowN, 4).NumberFormat = "@"
    ws.Cells(rowN, 2).Value = rng.Worksheet.Parent.Name
    ws.Cells(rowN, 3).Value = rng.Worksheet.Name
    ws.Cells(rowN, 4).Value = rng.Address
End Sub

Private Function ReadCellRef(ByVal ws As Object, ByVal rowN As Long) As Object
    Set ReadCellRef = Application.Workbooks(CStr(ws.Cells(rowN, 2).Value)).Worksheets(CStr(ws.Cells(rowN, 3).Value)).Range(CStr(ws.Cells(rowN, 4).Value))
End Function

Private Function WriteReport(ByRef items() As MisItem, ByVal m As Long, ByVal keyRng As Object, ByVal listRng As Object, ByVal safeOnly As Boolean) As Object
    Dim wb As Object, ws As Object, heads As Variant, i As Long, r As Long, nm As String
    Set wb = keyRng.Worksheet.Parent
    nm = "Eslesme_Raporu"
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets(nm).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = nm
    ws.Range("A1").Value = "Eşleşme raporu"
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Cells(2, 1).Value = "Bu tablo"
    PutCellRef ws, 2, keyRng
    ws.Cells(3, 1).Value = "Liste"
    PutCellRef ws, 3, listRng
    heads = Array("Bu tablodaki değer", "Listedeki değer", "Satır", "Neden", "Açıklama", "Düzelt", "Değişecek taraf", "Yeni değer", "Durum", "Tür")
    For i = 0 To 9
        ws.Cells(5, i + 1).Value = heads(i)
    Next i
    ws.Range("A5:J5").Font.Bold = True
    ws.Range("A5:J5").Font.Color = RGB(255, 255, 255)
    ws.Range("A5:J5").Interior.Color = RGB(22, 32, 44)
    r = 6
    If m > 0 Then
        ws.Range(ws.Cells(6, 1), ws.Cells(5 + m, 2)).NumberFormat = "@"
        ws.Range(ws.Cells(6, 8), ws.Cells(5 + m, 8)).NumberFormat = "@"
    End If
    For i = 1 To m
        ws.Cells(r, 1).Value = items(i).KeyRaw
        ws.Cells(r, 2).Value = items(i).ListRaw
        ws.Cells(r, 3).Value = items(i).Cnt
        ws.Cells(r, 4).Value = items(i).Reason
        ws.Cells(r, 5).Value = items(i).Detail
        If items(i).Safe Then
            ws.Cells(r, 6).Value = "Evet"
        Else
            ws.Cells(r, 6).Value = "Hayır"
        End If
        If items(i).FixKey Then
            ws.Cells(r, 7).Value = "Bu tablo"
            ws.Cells(r, 8).Value = items(i).ListRaw
        Else
            ws.Cells(r, 7).Value = "Liste"
            ws.Cells(r, 8).Value = items(i).KeyRaw
        End If
        If items(i).Reason = "Listede yok" Then ws.Cells(r, 8).Value = ""
        ' Tür: değiştirilecek hücrenin eski türü ve yeni değerin türü
        ws.Cells(r, 10).Value = IIf(items(i).KeyIsNum, "n", "s") & IIf(items(i).ListIsNum, "n", "s")
        r = r + 1
    Next i
    On Error Resume Next
    If m > 0 Then
        ws.Range(ws.Cells(6, 6), ws.Cells(5 + m, 7)).Interior.Color = RGB(255, 242, 204)
        ws.Range(ws.Cells(6, 8), ws.Cells(5 + m, 8)).Interior.Color = RGB(255, 242, 204)
        ReportValidation ws, m
    End If
    ws.Columns(10).Hidden = True
    ws.Columns(1).ColumnWidth = 26
    ws.Columns(2).ColumnWidth = 26
    ws.Columns(3).ColumnWidth = 7
    ws.Columns(4).ColumnWidth = 30
    ws.Columns(5).ColumnWidth = 48
    ws.Columns(6).ColumnWidth = 8
    ws.Columns(7).ColumnWidth = 15
    ws.Columns(8).ColumnWidth = 26
    ws.Columns(9).ColumnWidth = 24
    On Error GoTo 0
    Set WriteReport = ws
End Function

Private Sub ReportValidation(ByVal ws As Object, ByVal m As Long)
    ws.Range("L1").Value = "Evet"
    ws.Range("L2").Value = "Hayır"
    ws.Range("M1").Value = "Bu tablo"
    ws.Range("M2").Value = "Liste"
    ws.Columns(12).Hidden = True
    ws.Columns(13).Hidden = True
    ws.Range(ws.Cells(6, 6), ws.Cells(5 + m, 6)).Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$L$1:$L$2"
    ws.Range(ws.Cells(6, 7), ws.Cells(5 + m, 7)).Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$M$1:$M$2"
End Sub

Public Sub F_EslesmeUygula()
    Dim ws As Object
    On Error GoTo Fail
    Set ws = Nothing
    On Error Resume Next
    Set ws = Application.ActiveWorkbook.Worksheets("Eslesme_Raporu")
    On Error GoTo Fail
    If ws Is Nothing Then
        Say "Bu dosyada eşleşme raporu yok. Önce Eşleşme kontrolünü çalıştır."
        Exit Sub
    End If
    ApplyFixes ws, False
    Exit Sub
Fail:
    Oops
End Sub

Private Sub ReplaceIn(ByVal rng As Object, ByVal oldText As String, ByVal oldIsNum As Boolean, ByVal newText As String, ByVal newIsNum As Boolean, ByRef changed As Long)
    Dim arr As Variant, r As Long, s As String, isNum As Boolean, cellX As Object, nowFormula As Variant
    arr = ColumnArray(rng)
    For r = 1 To UBound(arr, 1)
        s = CellPlain(arr(r, 1), isNum)
        If isNum = oldIsNum And s = oldText And Len(s) > 0 Then
            Set cellX = rng.Cells(r, 1)
            If Not cellX.HasFormula Then
                RememberFix cellX
                If newIsNum Then
                    cellX.NumberFormat = "General"
                    cellX.Value = CDbl(newText)
                Else
                    If oldIsNum Then cellX.NumberFormat = "@"
                    cellX.Value = "'" & newText
                End If
                changed = changed + 1
            End If
        End If
    Next r
End Sub

Private Sub RememberFix(ByVal cellX As Object)
    mStepWrote = True
    mFixN = mFixN + 1
    If mFixN = 1 Then
        ReDim mFixCells(1 To 256)
        ReDim mFixOld(1 To 256)
    ElseIf mFixN > UBound(mFixCells) Then
        ReDim Preserve mFixCells(1 To mFixN * 2)
        ReDim Preserve mFixOld(1 To mFixN * 2)
    End If
    Set mFixCells(mFixN) = cellX
    mFixOld(mFixN) = cellX.Formula
End Sub

Private Sub ApplyFixes(ByVal ws As Object, ByVal safeOnly As Boolean)
    Dim keyRng As Object, listRng As Object, r As Long, lastR As Long, changed As Long, total As Long, side As String, tp As String, oldT As String, newT As String, keyNum As Boolean, listNum As Boolean, again As Long
    Dim keys As Variant, list As Variant, items() As MisItem, i As Long, rowsLeft As Long, skipped As Long
    Set keyRng = ReadCellRef(ws, 2)
    Set listRng = ReadCellRef(ws, 3)
    mFixN = 0
    Set mUndoSheet = Nothing
    lastR = 5
    Do While Len(CStr(ws.Cells(lastR + 1, 1).Formula)) > 0
        lastR = lastR + 1
    Loop
    For r = 6 To lastR
        If CStr(ws.Cells(r, 6).Value) = "Evet" And Len(CStr(ws.Cells(r, 9).Value)) = 0 Then
            newT = CStr(ws.Cells(r, 8).Value)
            If Len(newT) > 0 Then
                side = CStr(ws.Cells(r, 7).Value)
                tp = CStr(ws.Cells(r, 10).Value)
                keyNum = (Left$(tp, 1) = "n")
                listNum = (Right$(tp, 1) = "n")
                changed = 0
                If side = "Liste" Then
                    oldT = CStr(ws.Cells(r, 2).Value)
                    ReplaceIn listRng, oldT, listNum, newT, keyNum, changed
                Else
                    oldT = CStr(ws.Cells(r, 1).Value)
                    ReplaceIn keyRng, oldT, keyNum, newT, listNum, changed
                End If
                ws.Cells(r, 9).Value = changed & " hücre düzeltildi"
                total = total + changed
            End If
        End If
    Next r
    If mFixN > 0 Then
        On Error Resume Next
        Application.OnUndo "Eşleşme düzeltmelerini geri al", "'" & ThisWorkbook.Name & "'!Otoformul_GeriAl"
        On Error GoTo 0
    End If
    Application.Calculate
    keys = ColumnArray(keyRng)
    list = ColumnArray(listRng)
    again = DiagnoseKeys(keys, list, items)
    For i = 1 To again
        If Not ExcelFinds(items(i), listRng) Then rowsLeft = rowsLeft + items(i).Cnt
    Next i
    If rowsLeft > 0 Then
        Say total & " hücre düzeltildi. " & rowsLeft & " satır hâlâ eşleşmiyor. Eslesme_Raporu sayfasına bak. Ctrl+Z ile geri alabilirsin."
    Else
        Say total & " hücre düzeltildi. Tüm satırlar eşleşti. Ctrl+Z ile geri alabilirsin."
    End If
End Sub

Private Function NewSet() As Object
    Dim d As Object
    On Error Resume Next
    Set d = CreateObject("Scripting.Dictionary")
    On Error GoTo 0
    If d Is Nothing Then
        mColl = True
        Set NewSet = New Collection
    Else
        Set NewSet = d
    End If
End Function

' ---------- ETOPLA, EĞERSAY, EĞERORTALAMA ----------

Private Sub Conditional(ByVal fn As String, ByVal needsTarget As Boolean, ByVal headerBase As String)
    Dim errs As Long, cc As Object, t As TableCtx, perRow As Boolean, cSum As Object, critCells(1 To 3) As Object, crit(1 To 3) As String, n As Long, more As Boolean
    Dim i As Long, whole As Boolean, r1 As Long, r2 As Long, f As String, raw As String, valCol As Long, h As String, target As Object, dest As Object, home As Object, first As Object
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    perRow = AskYes("Evet: Tablodaki her satır için ayrı hesapla (yeni sütun açılır)." & vbCrLf & "Hayır: Yazacağım koşula göre tek sonuç hesapla (bir hücreye yazılır).")
    Set home = t.outWs
    If needsTarget Then
        Set cSum = PickCell("Hesaplanacak sayı sütunundan bir hücre seç. Başka sayfa da olabilir.")
        If cSum Is Nothing Then Exit Sub
    End If
    more = True
    Do While more And n < 3
        Set cc = PickCell("Koşulun bakılacağı sütundan bir hücre seç.")
        If cc Is Nothing Then Exit Sub
        n = n + 1
        Set critCells(n) = cc
        If perRow Then
            If Not PickSameSheet(t, "Bu tablodaki hangi sütunun değeri aransın? Bir hücre seç.", valCol) Then Exit Sub
            crit(n) = RowRef(t, valCol)
        Else
            If Not AskText("Ölçüt ne olsun?" & vbCrLf & "Örnek: Ege, >100, <>0, Ege* (Ege ile başlayan)", "", raw) Then Exit Sub
            crit(n) = CriteriaLit(raw)
        End If
        If n < 3 Then more = AskYes("Başka koşul eklensin mi?")
    Loop
    If n = 0 Then Exit Sub
    If needsTarget Then Set first = cSum Else Set first = critCells(1)
    whole = ColumnIsClean(first)
    For i = 1 To n
        whole = whole And ColumnIsClean(critCells(i))
    Next i
    DataRows first, r1, r2
    If needsTarget Then f = SpanRef(cSum.Worksheet, cSum.Column, cSum.Column, whole, r1, r2, home) & ","
    For i = 1 To n
        f = f & SpanRef(critCells(i).Worksheet, critCells(i).Column, critCells(i).Column, whole, r1, r2, home) & "," & crit(i)
        If i < n Then f = f & ","
    Next i
    f = "=" & fn & "(" & f & ")"
    If perRow Then
        If needsTarget Then h = headerBase & " " & CStr(cSum.Worksheet.Cells(cSum.CurrentRegion.Row, cSum.Column).Text) Else h = headerBase
        errs = NewColumn(t, h, f, "", target)
        If n = 1 And critCells(1).Worksheet.Name <> t.ws.Name Then
            Dim rr1 As Long, rr2 As Long
            DataRows critCells(1), rr1, rr2
            MismatchFlow t.ws.Range(t.ws.Cells(t.firstRow, valCol), t.ws.Cells(t.lastRow, valCol)), critCells(1).Worksheet.Range(critCells(1).Worksheet.Cells(rr1, critCells(1).Column), critCells(1).Worksheet.Cells(rr2, critCells(1).Column)), h
        Else
            Finish errs, h
        End If
    Else
        Set dest = PickExact("Sonuç hangi hücreye yazılsın?")
        If dest Is Nothing Then Exit Sub
        If Len(CStr(dest.Formula)) > 0 Then
            If Not mReplay Then
                If Not AskYesUI("Bu hücre dolu. Üzerine yazılsın mı?") Then Exit Sub
            End If
        End If
        SaveUndo dest
        If dest.Worksheet.Name <> home.Name Then f = RebuildForSheet(f, critCells, n, cSum, needsTarget, whole, r1, r2, dest.Worksheet, crit, fn)
        dest.Formula = f
        Application.Calculate
        Finish CountErrors(dest), headerBase
    End If
    Exit Sub
Fail:
    Oops
End Sub

' Sonuç başka sayfaya yazılıyorsa başvurular o sayfaya göre yeniden kurulur
Private Function RebuildForSheet(ByVal f As String, ByRef critCells() As Object, ByVal n As Long, ByVal cSum As Object, ByVal needsTarget As Boolean, ByVal whole As Boolean, ByVal r1 As Long, ByVal r2 As Long, ByVal home As Object, ByRef crit() As String, ByVal fn As String) As String
    Dim s As String, i As Long
    If needsTarget Then s = SpanRef(cSum.Worksheet, cSum.Column, cSum.Column, whole, r1, r2, home) & ","
    For i = 1 To n
        s = s & SpanRef(critCells(i).Worksheet, critCells(i).Column, critCells(i).Column, whole, r1, r2, home) & "," & crit(i)
        If i < n Then s = s & ","
    Next i
    RebuildForSheet = "=" & fn & "(" & s & ")"
End Function

Public Sub F_Etopla()
    Conditional "SUMIFS", True, "Toplam"
End Sub
Public Sub F_Egersay()
    Conditional "COUNTIFS", False, "Kayıt sayısı"
End Sub
Public Sub F_EgerOrtalama()
    Conditional "AVERAGEIFS", True, "Ortalama"
End Sub

' ---------- Toplam satırı ----------

Private Sub SummaryRow(ByVal fn As String, ByVal label As String)
    Dim t As TableCtx, sel As Object, c As Long, c1 As Long, c2 As Long, rowN As Long, written As Long, L As String, rng As Object, cellS As Object, skip As Long
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    Set sel = Application.Selection
    c1 = sel.Column
    c2 = sel.Column + sel.Columns.Count - 1
    If c1 < t.firstCol Then c1 = t.firstCol
    If c2 > t.lastCol Then c2 = t.lastCol
    rowN = t.lastRow + 1
    If Application.WorksheetFunction.CountA(t.ws.Range(t.ws.Cells(rowN, c1), t.ws.Cells(rowN, c2))) > 0 Then
        Say "Tablonun hemen altındaki satır dolu. Önce bir satır aç."
        Exit Sub
    End If
    SaveUndo t.ws.Range(t.ws.Cells(rowN, t.firstCol), t.ws.Cells(rowN, t.lastCol))
    For c = c1 To c2
        Set rng = t.ws.Range(t.ws.Cells(t.firstRow, c), t.ws.Cells(t.lastRow, c))
        If fn = "COUNTA" Or Application.WorksheetFunction.Count(rng) > 0 Then
            L = ColLetters(c)
            Set cellS = t.ws.Cells(rowN, c)
            cellS.Formula = "=" & fn & "(" & L & t.firstRow & ":" & L & t.lastRow & ")"
            If fn = "SUM" Or fn = "AVERAGE" Or fn = "MAX" Or fn = "MIN" Then cellS.NumberFormat = t.ws.Cells(t.lastRow, c).NumberFormat
            cellS.Font.Bold = True
            written = written + 1
        Else
            skip = skip + 1
        End If
    Next c
    If written = 0 Then
        Say "Seçili sütunlarda sayı yok. Sayılar metin olarak kayıtlı olabilir, önce Sayıya çevir'i dene."
        Exit Sub
    End If
    If Len(CStr(t.ws.Cells(rowN, t.firstCol).Formula)) = 0 Then
        t.ws.Cells(rowN, t.firstCol).Value = label
        t.ws.Cells(rowN, t.firstCol).Font.Bold = True
    End If
    Finish 0, label
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_Toplam()
    SummaryRow "SUM", "Toplam"
End Sub
Public Sub F_Ortalama()
    SummaryRow "AVERAGE", "Ortalama"
End Sub
Public Sub F_Say()
    SummaryRow "COUNT", "Sayı adedi"
End Sub
Public Sub F_DoluSay()
    SummaryRow "COUNTA", "Dolu hücre"
End Sub
Public Sub F_Mak()
    SummaryRow "MAX", "En büyük"
End Sub
Public Sub F_Min()
    SummaryRow "MIN", "En küçük"
End Sub

' ---------- Araç ----------

Public Sub F_DegereCevir()
    Dim rng As Object
    On Error GoTo Fail
    If TypeName(Application.Selection) <> "Range" Then Exit Sub
    Set rng = Application.Selection
    SaveUndo rng
    rng.Value = rng.Value
    Exit Sub
Fail:
    Oops
End Sub

' ---------- Kayıt ----------

Public Function EncodeU(ByVal s As String) As String
    Dim i As Long, c As Long, r As String
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If c < 0 Then c = c + 65536
        If c >= 32 And c <= 126 And c <> 92 Then
            r = r & Mid$(s, i, 1)
        Else
            r = r & "\u" & Right$("000" & Hex$(c), 4)
        End If
    Next i
    EncodeU = r
End Function

Private Sub LogLine(ByVal s As String)
    If mInMismatch Then Exit Sub
    mBuf = mBuf & s & vbLf
End Sub

Private Function SheetToken(ByVal c As Object) As String
    If c.Worksheet.Name = mStepSheet Then
        SheetToken = "."
    ElseIf c.Worksheet.Name = OutSheetName(mStepSheet) Then
        SheetToken = "@"
    Else
        SheetToken = EncodeU(c.Worksheet.Name)
    End If
End Function

Private Function HeaderOfCell(ByVal c As Object) As String
    Dim region As Object
    On Error Resume Next
    Set region = c.CurrentRegion
    HeaderOfCell = CStr(c.Worksheet.Cells(region.Row, c.Column).Text)
    On Error GoTo 0
End Function

Private Sub BeginStep(ByVal cmd As String)
    mStepWrote = False
    mStepFix = False
    If mReplay Then Exit Sub
    mStepCmd = cmd
    mBuf = ""
    mStepActive = ""
    mStepExtra = ""
    On Error Resume Next
    mStepSheet = Application.ActiveSheet.Name
    mStepActive = HeaderOfCell(Application.ActiveCell)
    If cmd = "F_Toplam" Or cmd = "F_Ortalama" Or cmd = "F_Say" Or cmd = "F_DoluSay" Or cmd = "F_Mak" Or cmd = "F_Min" Then
        Dim c As Long, sel As Object
        Set sel = Application.Selection
        For c = 1 To sel.Columns.Count
            mStepExtra = mStepExtra & EncodeU(HeaderOfCell(sel.Cells(1, c))) & vbTab
        Next c
    End If
    On Error GoTo 0
End Sub

Private Sub AppendLog(ByVal txtLine As String)
    mLogN = mLogN + 1
    If mLogN = 1 Then
        ReDim mLog(1 To 64)
    ElseIf mLogN > UBound(mLog) Then
        ReDim Preserve mLog(1 To mLogN * 2)
    End If
    mLog(mLogN) = txtLine
End Sub

Private Sub EndStep()
    Dim parts As Variant, i As Long, lines As Variant, oneLine As String
    If mReplay Or Not mStepWrote Then Exit Sub
    If mStepCmd = "F_EslesmeUygula" Or mStepCmd = "F_EgerHata" Or mStepCmd = "F_DegereCevir" Then Exit Sub
    If Len(mStepExtra) > 0 Then
        parts = Split(mStepExtra, vbTab)
        For i = LBound(parts) To UBound(parts)
            If Len(parts(i)) > 0 Then AppendLog "S" & vbTab & mStepCmd & vbTab & parts(i) & vbTab & OutModeName() & vbTab & "0"
        Next i
        Exit Sub
    End If
    AppendLog "S" & vbTab & mStepCmd & vbTab & EncodeU(mStepActive) & vbTab & OutModeName() & vbTab & IIf(mStepFix, "1", "0")
    If Len(mBuf) > 0 Then
        lines = Split(mBuf, vbLf)
        For i = LBound(lines) To UBound(lines)
            oneLine = lines(i)
            If Len(oneLine) > 0 Then AppendLog oneLine
        Next i
    End If
End Sub

Private Function OutModeName() As String
    If mOutMode = "sheet" Then OutModeName = "sheet" Else OutModeName = "right"
End Function

' ---------- Senaryo çalıştırma ----------

Private Function NextItem(ByVal kind As String) As Variant
    Dim p As Variant
    mQI = mQI + 1
    If mQI > mQN Then
        mRepAbort = True
        NextItem = Array("")
        Exit Function
    End If
    p = Split(mQ(mQI), vbTab)
    If p(0) <> kind Then
        mRepAbort = True
        NextItem = Array("")
        Exit Function
    End If
    NextItem = p
End Function

Private Function FindSheet(ByVal token As String) As Object
    Dim nm As String, wb As Object, w As Object
    If token = "." Then
        Set FindSheet = mRepWs
        Exit Function
    End If
    If token = "@" Then
        Set FindSheet = FindInBook(mRepWs, OutSheetName(mRepWs.Name))
        Exit Function
    End If
    nm = TX(token)
    Set FindSheet = FindInBook(mRepWs, nm)
    If Not FindSheet Is Nothing Then Exit Function
    On Error Resume Next
    For Each wb In Application.Workbooks
        For Each w In wb.Worksheets
            If FoldTr(w.Name) = FoldTr(nm) Then
                Set FindSheet = w
                On Error GoTo 0
                Exit Function
            End If
        Next w
    Next wb
    On Error GoTo 0
End Function

' Sütun adını sayfanın ilk satırlarında arar; büyük/küçük harf ve Türkçe karakter farkını yok sayar
Private Function FindHeaderCell(ByVal ws As Object, ByVal header As String) As Object
    Dim used As Object, r As Long, c As Long, lastC As Long, firstC As Long, r0 As Long, want As String, t2 As String
    If Len(header) = 0 Then Exit Function
    want = FoldTr(header)
    Set used = ws.UsedRange
    r0 = used.Row
    firstC = used.Column
    lastC = used.Column + used.Columns.Count - 1
    For r = r0 To r0 + 30
        For c = firstC To lastC
            t2 = CStr(ws.Cells(r, c).Text)
            If Len(t2) > 0 Then
                If FoldTr(t2) = want Then
                    Set FindHeaderCell = ws.Cells(r, c)
                    Exit Function
                End If
            End If
        Next c
    Next r
End Function

Private Function ReplayPick(ByVal prompt As String) As Object
    Dim it As Variant, ws As Object, header As String, c As Object
    it = NextItem("P")
    If mRepAbort Then Exit Function
    header = TX(CStr(it(2)))
    Set ws = FindSheet(CStr(it(1)))
    If Not ws Is Nothing Then Set c = FindHeaderCell(ws, header)
    If c Is Nothing Then
        Set c = AskCellUI("Senaryo [" & header & "] sütununu arıyor ama bulamadı. Karşılığı olan sütundan bir hücre seç. Vazgeçersen bu adım atlanır.")
        If c Is Nothing Then
            mRepAbort = True
            mRepNotes = mRepNotes & header & " sütunu bulunamadı, adım atlandı." & vbCrLf
            Exit Function
        End If
    End If
    Set ReplayPick = c
End Function

Private Function ScenarioFolder() As String
    Dim f As String
    f = Application.UserLibraryPath & "Otopano_Senaryolar" & Application.PathSeparator
    On Error Resume Next
    If Len(Dir$(f, vbDirectory)) = 0 Then MkDir f
    On Error GoTo 0
    ScenarioFolder = f
End Function

Private Function SafeFile(ByVal s As String) As String
    Dim i As Long, ch As String, r As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr("\/:*?""<>|", ch) = 0 Then r = r & ch
    Next i
    If Len(Trim$(r)) = 0 Then r = "Senaryo"
    SafeFile = Trim$(r)
End Function

Public Sub S_KaydiSifirla()
    mLogN = 0
    Say "Kayıt temizlendi. Bundan sonraki formüller yeni senaryoya yazılır."
End Sub

Private Function StepCount() As Long
    Dim i As Long
    For i = 1 To mLogN
        If Left$(mLog(i), 2) = "S" & vbTab Then StepCount = StepCount + 1
    Next i
End Function

Public Sub S_SenaryoKaydet()
    Dim nm As String, f As Integer, i As Long, path As String
    On Error GoTo Fail
    If StepCount() = 0 Then
        Say "Kaydedilecek işlem yok. Excel'i açtıktan sonra eklediğin formüller otomatik kaydedilir."
        Exit Sub
    End If
    If Not AskTextUI(StepCount() & " adım kaydedilecek. Senaryonun adı?", "Aylık rapor", nm) Then Exit Sub
    path = ScenarioFolder() & SafeFile(nm) & ".otopano"
    f = FreeFile
    Open path For Output As #f
    Print #f, "OTOPANO-SENARYO 1"
    For i = 1 To mLogN
        Print #f, mLog(i)
    Next i
    Close #f
    mLogN = 0
    Say "Kaydedildi: " & path & vbCrLf & "Bu dosyayı başkasına gönderebilirsin. Yeni kayıt başladı."
    Exit Sub
Fail:
    Oops
End Sub

Private Function ChooseScenario() As String
    Dim folder As String, nm As String, list(1 To 60) As String, n As Long, s As String, ans As String, v As Variant
    folder = ScenarioFolder()
    On Error Resume Next
    nm = Dir$(folder & "*.otopano")
    Do While Len(nm) > 0 And n < 60
        n = n + 1
        list(n) = nm
        s = s & n & " = " & Left$(nm, Len(nm) - 8) & vbCrLf
        nm = Dir$()
    Loop
    On Error GoTo 0
    If Not AskTextUI("Hangi senaryo çalışsın? Tablonda bir hücre seçili olmalı." & vbCrLf & vbCrLf & s & "0 = Başka bir dosya seç", IIf(n > 0, "1", "0"), ans) Then Exit Function
    If ans = "0" Then
        v = Application.GetOpenFilename(FileFilter:="Otopano senaryosu,*.otopano", Title:="Senaryo seç")
        If VarType(v) <> vbBoolean Then ChooseScenario = CStr(v)
        Exit Function
    End If
    If Not IsDigitsOnly(ans) Then Exit Function
    If CLng(ans) < 1 Or CLng(ans) > n Then Exit Function
    ChooseScenario = folder & list(CLng(ans))
End Function

Public Sub S_SenaryoCalistir()
    Dim path As String
    path = ChooseScenario()
    If Len(path) = 0 Then Exit Sub
    RunScenarioFile path
End Sub

Private Function AllowedCommand(ByVal cmd As String) As Boolean
    ' Senaryo dosyası yalnızca menüdeki formül komutlarını çağırabilir
    Dim items As Variant, i As Long
    If Left$(cmd, 2) <> "F_" Then Exit Function
    items = CommandList()
    For i = 0 To UBound(items)
        If Left$(items(i), Len(cmd) + 1) = cmd & "|" Then
            AllowedCommand = True
            Exit Function
        End If
    Next i
End Function

Private Sub RunCommand(ByVal cmd As String)
    Application.Run "'" & ThisWorkbook.Name & "'!" & cmd
End Sub

Public Sub RunScenarioFile(ByVal path As String)
    Dim content As String, f As Integer, txtLine As String, fileLines As Variant, n As Long, i As Long, j As Long, p As Variant, doneN As Long, skipN As Long, region As Object, cell0 As Object, keepMode As String, totalN As Long, w As Object
    On Error GoTo Fail
    If TypeName(Application.ActiveSheet) <> "Worksheet" Then
        Say "Önce tablonun bulunduğu sayfayı aç."
        Exit Sub
    End If
    Set w = Application.ActiveSheet
    If Application.WorksheetFunction.CountA(Application.ActiveCell.CurrentRegion) = 0 Then
        Say "Önce tablonun içinde bir hücre seç."
        Exit Sub
    End If
    f = FreeFile
    Open path For Input As #f
    Do While Not EOF(f)
        Line Input #f, txtLine
        n = n + 1
        content = content & txtLine & vbLf
    Loop
    Close #f
    fileLines = Split(vbLf & content, vbLf)
    If n = 0 Then
        Say "Senaryo dosyası boş."
        Exit Sub
    End If
    If Left$(fileLines(1), 15) <> "OTOPANO-SENARYO" Then
        Say "Bu bir Otopano senaryosu değil."
        Exit Sub
    End If
    keepMode = mOutMode
    mReplay = True
    mRepNotes = ""
    Set mRepWs = w
    i = 2
    Do While i <= n
        p = Split(fileLines(i), vbTab)
        If p(0) = "S" Then
            totalN = totalN + 1
            ReDim mQ(1 To n)
            mQN = 0
            mQI = 0
            j = i + 1
            Do While j <= n
                If Left$(fileLines(j), 2) = "S" & vbTab Then Exit Do
                mQN = mQN + 1
                mQ(mQN) = fileLines(j)
                j = j + 1
            Loop
            If RunOneStep(p) Then doneN = doneN + 1 Else skipN = skipN + 1
            i = j
        Else
            i = i + 1
        End If
    Loop
    mReplay = False
    mOutMode = keepMode
    w.Activate
    MsgBox doneN & " / " & totalN & " adım çalıştı." & IIf(skipN > 0, " " & skipN & " adım atlandı.", "") & IIf(Len(mRepNotes) > 0, vbCrLf & vbCrLf & mRepNotes, ""), vbInformation, "Otoformül"
    Exit Sub
Fail:
    mReplay = False
    Oops
End Sub

Private Function RunOneStep(ByVal p As Variant) As Boolean
    Dim cmd As String, header As String, c As Object
    cmd = CStr(p(1))
    If Not AllowedCommand(cmd) Then
        mRepNotes = mRepNotes & cmd & " bu sürümde yok veya izinli değil." & vbCrLf
        Exit Function
    End If
    header = TX(CStr(p(2)))
    mOutMode = CStr(p(3))
    mRepFix = (CStr(p(4)) = "1")
    mRepAbort = False
    mRepWs.Activate
    Set c = FindHeaderCell(mRepWs, header)
    If c Is Nothing Then
        Set c = AskCellUI("Senaryo [" & header & "] sütununu arıyor ama bulamadı. Karşılığı olan sütundan bir hücre seç. Vazgeçersen bu adım atlanır.")
        If c Is Nothing Then
            mRepNotes = mRepNotes & header & " sütunu bulunamadı, adım atlandı." & vbCrLf
            Exit Function
        End If
    End If
    ' Başlığın altındaki ilk veri hücresi
    c.Worksheet.Cells(c.Row + 1, c.Column).Select
    mStepWrote = False
    RunCommand cmd
    RunOneStep = mStepWrote And Not mRepAbort
End Function

' ---------- Sırayla formül ve çıktı yeri ----------

Public Sub S_CiktiYeri()
    Dim ans As String
    If Not AskTextUI("Yeni formüller nereye yazılsın?" & vbCrLf & "1 = Tablonun sağına, yeni sütun" & vbCrLf & "2 = Ayrı sayfaya (sayfa adı: ... hesap)" & vbCrLf & vbCrLf & "Şu an: " & IIf(mOutMode = "sheet", "Ayrı sayfa", "Tablonun sağı"), IIf(mOutMode = "sheet", "2", "1"), ans) Then Exit Sub
    If ans = "2" Then mOutMode = "sheet" Else mOutMode = "right"
End Sub

Public Sub S_SiraylaEkle()
    Dim again As Boolean
    again = True
    Do While again
        If Not PickFromList() Then Exit Do
        again = AskYesUI("Sıradaki formüle geçilsin mi?")
    Loop
End Sub

' ---------- Liste ve menü ----------

Private Function CommandList() As Variant
    Dim a As Variant, b As Variant, out() As String, i As Long, n As Long
    a = BaseCommands()
    b = MergeLists(ExtraCommands(), KatalogCommands())
    n = UBound(a) + UBound(b) + 1
    ReDim out(0 To n)
    For i = 0 To UBound(a)
        out(i) = LxItem(a(i))
    Next i
    For i = 0 To UBound(b)
        out(UBound(a) + 1 + i) = LxItem(b(i))
    Next i
    CommandList = out
End Function

Private Function BaseCommands() As Variant
    BaseCommands = Array( _
        "F_Duseyara|DÜŞEYARA: başka listeden değer getir", "F_Etopla|ÇOKETOPLA: koşullu toplam", "F_Egersay|ÇOKEĞERSAY: koşullu sayım", "F_EgerOrtalama|ÇOKEĞERORTALAMA: koşullu ortalama", "F_EslesmeKontrol|Eşleşme kontrolü: neden eşleşmiyor?", "F_EslesmeUygula|Eşleşme düzeltmelerini uygula", _
        "F_Eger|EĞER: koşula göre yaz (VE, YADA dahil)", "F_EgerHata|EĞERHATA: seçili formülleri sar", _
        "F_Toplam|TOPLA", "F_Ortalama|ORTALAMA", "F_Say|BAĞ_DEĞ_SAY: sayı adedi", "F_DoluSay|BAĞ_DEĞ_DOLU_SAY: dolu hücre", "F_Mak|MAK: en büyük", "F_Min|MİN: en küçük", _
        "F_Kirp|KIRP: fazla boşlukları sil", "F_Birlestir|Sütunları birleştir", "F_Buyuk|BÜYÜKHARF", "F_Kucuk|KÜÇÜKHARF", "F_Yazim|YAZIM.DÜZENİ", "F_Soldan|SOLDAN", "F_Sagdan|SAĞDAN", "F_Parcaal|PARÇAAL", "F_Uzunluk|UZUNLUK", "F_SayiyaCevir|SAYIYAÇEVİR", _
        "F_Yil|YIL", "F_Ay|AY", "F_Gun|GÜN", "F_BugunFark|BUGÜN: geçen gün", "F_TarihFarki|ETARİHLİ: iki tarih farkı", _
        "F_Yuvarla|YUVARLA", "F_Pay|Toplam içindeki pay", "F_YuzdeDegisim|Yüzde değişim", "F_Sira|Sıra: büyükten küçüğe", "F_YurumeToplam|Birikimli toplam", _
        "F_DegereCevir|Formülleri değere çevir", _
        "Otopano_Tara|1. Dosyaları tara", "Otopano_BirlestirVePano|2. Birleştir ve pano kur", "Otopano_Pano|Yalnızca panoyu yenile", _
        "S_SiraylaEkle|Sırayla formül ekle", "S_CiktiYeri|Çıktı yeri: sağa veya ayrı sayfa", "S_SenaryoKaydet|Senaryoyu kaydet", "S_SenaryoCalistir|Senaryo çalıştır", "S_KaydiSifirla|Kaydı sıfırla", _
        "G_Yaz|Yazarak grafik iste", "G_Onerilen|Grafik listesi (hepsi, süzülebilir)", "G_Dilimleyici|Dilimleyici ekle", "G_Kpi|KPI kartı ekle", "G_GrafikListesi|Grafikleri gizle veya aç", "G_YerImiKaydet|Yer imi kaydet", "G_YerImiAc|Yer imi aç", "G_Yenile|Panoyu yenile", "G_Iliski|Tablolar arası ilişki", _
        "F_Eposta|E-posta ayıkla", "F_Telefon|Telefon ayıkla", "F_Link|Link ayıkla", "F_SayiAyikla|Sayı ayıkla", "F_Arasi|İki işaret arasını al", "F_Maske|Veriyi maskele", _
        "F_TurkceOnar|Bozuk Türkçe karakter onar", "F_Temizle|TEMİZ + KIRP", "F_YerineKoy|YERİNEKOY", "F_BuyukTr|Türkçe büyük harf", "F_KucukTr|Türkçe küçük harf", "F_DuzgunTr|Türkçe kelime başı büyük", "F_SifirTamamla|Baştaki sıfırı tamamla", "F_SayiYazi|Sayıyı yazıya çevir", "F_TarihOnar|Tarih onar", _
        "F_Caprazara|ÇAPRAZARA", "F_YinelenenSay|Tekrar sayısı (EĞERSAY)", "F_EsitMi|İki sütun aynı mı (ÖZDEŞ)", "F_Aralik|Aralığa göre not ver (iç içe EĞER)", _
        "F_Ceyrek|Çeyrek", "F_Hafta|Hafta numarası", "F_HaftaGunu|HAFTANINGÜNÜ", "F_AySonu|SERİAY: ay sonu", "F_AyEkle|SERİTARİH: ay ekle", "F_IsGunu|TAMİŞGÜNÜ: iş günü farkı", _
        "F_Mutlak|MUTLAK", "F_Tamsayi|TAMSAYI", "F_YukariYuvarla|YUKARIYUVARLA", "F_AsagiYuvarla|AŞAĞIYUVARLA", "F_Mod|MOD: kalan", "F_ArtiYuzde|Yüzde ekle veya düş", _
        "F_Medyan|ORTANCA", "F_StdSapma|STDSAPMA", "F_AltToplam|ALTTOPLAM: süzgece duyarlı", _
        "X_KirpYerinde|Seçimde boşlukları sil", "X_SayiyaYerinde|Seçimde metni sayıya çevir", "X_TariheYerinde|Seçimde metni tarihe çevir", "X_TurkceYerinde|Seçimde Türkçe karakter onar", "X_AsagiDoldur|Birleştirilmişleri çöz, aşağı doldur", "X_BosSatirSil|Boş satırları sil", "X_BosSutunSil|Boş sütunları sil", "X_BaslikTemizle|Başlıkları temizle", _
        "X_YinelenenVurgula|Yinelenenleri renkle vurgula", "X_BenzersizListe|Benzersiz liste çıkar", "X_ListeKarsilastir|İki listeyi karşılaştır", "X_SatirRenklendir|Satırları sırayla renklendir", _
        "X_SayfalaraBol|Değere göre sayfalara böl", "X_PivotAc|Pivotu aç (uzun biçim)", "X_TarihAraligi|Tarih aralığı oluştur", "X_VeriProfili|Veri profili", _
        "X_DenetimRaporu|Denetim raporu", "X_FormulluSec|Formüllü hücreleri seç", "X_HataliSec|Hatalı formülleri seç", "X_TutarsizSec|Tutarsız formülleri seç", "X_SabitSec|Sabit değerleri seç", "X_BosSec|Boş hücreleri seç", "X_MetinSayiSec|Metin kayıtlı sayıları seç", "X_GizliSayfalarAc|Gizli sayfaları aç", _
        "X_RengeGoreSay|Renge göre say ve topla", "X_Madde|Madde işareti ekle", "X_PdfAktar|Sayfayı PDF yap", _
        "G_Etkilesim|Tooltip, drillthrough, yer imi: nerede olsun", "G_Detay|Detaya git (drillthrough)", "G_YerImiSil|Yer imi sil")
End Function

Private Function MenuGroups() As Variant
    MenuGroups = MergeLists(MenuGroupsBase(), KatalogGroups())
End Function

Private Function MenuGroupsBase() As Variant
    MenuGroupsBase = Array("Grafik ve pano|43|51", "Etkileşimler|113|115", "Analiz|146|146", "Küp ve arşiv|147|154", "Finans|138|141", "Pano kur (dosyalardan)|35|37", "Sırayla ekle ve senaryo|38|42", _
        "Arama ve koşullu hesap|0|5", "Arama: ek|67|70", "Mantık|6|7", "Toplam satırı|8|13", "Toplam satırı: ek|83|85", _
        "Metin|14|23", "Metin: ek|58|66", "Ayıklama ve maskeleme|52|57", _
        "Tarih|24|28", "Tarih: ek|71|76", "Sayı|29|33", "Sayı: ek|77|82", _
        "Metin: kelime ve işaret|116|121", "Mantık: ek|122|125", "Sayı: sütun hesabı|126|131", "Tarih: ad ve iş günü|132|137", "İstatistik satırı|142|145", "Temizleme (seçim)|86|93", "Karşılaştırma ve renk|94|97", "Özet ve dönüştürme|98|101", "Formül denetimi|102|109", "Pratik|110|112")
End Function

Public Sub Otoformul_Liste()
    Dim x As Boolean
    x = PickFromList()
End Sub

Private Function PickFromList() As Boolean
    ' Excel soru kutusu 1024 karakterle sınırlı: önce grup, sonra komut
    Dim items As Variant, groups As Variant, i As Long, s As String, ans As String, n As Long, p As Variant, g As Variant, first As Long, last As Long
    items = CommandList()
    groups = MenuGroups()
    Dim nG As Long, vis As Variant
    groups = MergedGroups()
    nG = UBound(groups) + 1
    For i = 0 To UBound(groups)
        g = Split(groups(i), "|")
        s = s & (i + 1) & " = " & LX(CStr(g(0))) & vbCrLf
    Next i
    If Not AskTextUI("Hangi grup?" & vbCrLf & vbCrLf & s, "", ans) Then Exit Function
    If Not IsDigitsOnly(ans) Then Exit Function
    n = CLng(ans)
    If n < 1 Or n > nG Then Exit Function
    g = Split(groups(n - 1), "|")
    vis = Split(g(1), ",")
    s = ""
    For i = 0 To UBound(vis)
        p = Split(items(CLng(vis(i))), "|")
        s = s & (i + 1) & " = " & p(1) & vbCrLf
    Next i
    If Not AskTextUI(LX(CStr(g(0))) & vbCrLf & vbCrLf & s, "", ans) Then Exit Function
    If Not IsDigitsOnly(ans) Then Exit Function
    n = CLng(ans)
    If n < 1 Or n > UBound(vis) + 1 Then Exit Function
    p = Split(items(CLng(vis(n - 1))), "|")
    RunCommand CStr(p(0))
    PickFromList = True
End Function

Public Sub Auto_Open()
    BuildMenu
End Sub

Public Sub Auto_Close()
    RemoveMenu
    On Error Resume Next
    Application.OnKey "^+q"
    On Error GoTo 0
End Sub

Private Sub RemoveMenu()
    Dim b As Object
    On Error Resume Next
    Set b = Application.CommandBars("Worksheet Menu Bar").FindControl(Tag:=MENU_TAG)
    Do While Not b Is Nothing
        b.Delete
        Set b = Nothing
        Set b = Application.CommandBars("Worksheet Menu Bar").FindControl(Tag:=MENU_TAG)
    Loop
    On Error GoTo 0
End Sub

Private Sub AddGroup(ByVal root As Object, ByVal caption As String, ByVal idList As String, ByVal items As Variant)
    Dim g As Object, i As Long, p As Variant, b As Object, ids As Variant
    ids = Split(idList, ",")
    Set g = root.Controls.Add(Type:=10, Temporary:=True)
    g.Caption = LX(caption)
    For i = 0 To UBound(ids)
        p = Split(items(CLng(ids(i))), "|")
        Set b = g.Controls.Add(Type:=1, Temporary:=True)
        b.Caption = p(1)
        b.OnAction = "'" & ThisWorkbook.Name & "'!" & p(0)
        b.Style = 2
    Next i
End Sub

Private Sub BuildMenu()
    Dim m As Object, items As Variant, b As Object, gr As Variant, gp As Variant, k As Long
    RemoveMenu
    items = CommandList()
    On Error Resume Next
    Set m = Application.CommandBars("Worksheet Menu Bar").Controls.Add(Type:=10, Temporary:=True)
    m.Caption = "Otoformül"
    m.Tag = MENU_TAG
    Set b = m.Controls.Add(Type:=1, Temporary:=True)
    b.Caption = "Ne yapmak istiyorsun? (Ctrl+Shift+Q)"
    b.OnAction = "'" & ThisWorkbook.Name & "'!X_KomutAra"
    b.Style = 2
    gr = MergedGroups()
    For k = 0 To UBound(gr)
        gp = Split(gr(k), "|")
        AddGroup m, CStr(gp(0)), CStr(gp(1)), items
    Next k
    Set b = m.Controls.Add(Type:=1, Temporary:=True)
    b.Caption = "Formülleri değere çevir"
    b.OnAction = "'" & ThisWorkbook.Name & "'!F_DegereCevir"
    b.Style = 2
    Set b = m.Controls.Add(Type:=1, Temporary:=True)
    b.Caption = "Türkçe / English"
    b.OnAction = "'" & ThisWorkbook.Name & "'!X_Dil"
    b.Style = 2
    Set b = m.Controls.Add(Type:=1, Temporary:=True)
    b.Caption = "Bütün komutlar"
    b.OnAction = "'" & ThisWorkbook.Name & "'!Otoformul_Liste"
    b.Style = 2
    Application.OnKey "^+q", "'" & ThisWorkbook.Name & "'!X_KomutAra"
    On Error GoTo 0
End Sub

Public Sub Otoformul_Kur()
    Dim target As String, a As Object
    target = Application.UserLibraryPath & "Otoformul.xlam"
    If MsgBox("Otoformül şu klasöre eklenti olarak kaydedilip etkinleştirilecek:" & vbCrLf & target, vbOKCancel + vbQuestion, "Otoformül") <> vbOK Then Exit Sub
    On Error GoTo Fail
    Application.DisplayAlerts = False
    ThisWorkbook.SaveAs Filename:=target, FileFormat:=55
    Application.DisplayAlerts = True
    Set a = Application.AddIns.Add(Filename:=target, CopyFile:=False)
    a.Installed = True
    BuildMenu
    MsgBox "Kurulum bitti. Düğmeler Eklentiler sekmesinde, Otoformül menüsünde. Kısayol: Ctrl+Shift+Q.", vbInformation, "Otoformül"
    Exit Sub
Fail:
    Application.DisplayAlerts = True
    MsgBox "Kurulum olmadı: " & Err.Description, vbExclamation, "Otoformül"
End Sub
