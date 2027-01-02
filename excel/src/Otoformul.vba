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
    KeyIsDate As Boolean
    ListIsDate As Boolean
End Type

' Eşleşme düzeltmesinde bir sütunun belleğe alınmış hâli: her değerin satırları (Nxt zinciri), eski biçimler
Private Type SideData
    Rng As Object
    Arr As Variant
    Raw As Variant
    Idx As Object
    Nxt As Variant
    Fmt As String
    NoF As Boolean
End Type

' Eşleşme teşhisinin tarih, sıfır ve ad dizinleri (DiagnoseKeys kurar)
Private mEsDate As Object
Private mEsZero As Object
Private mEsZeroDup As Object
Private mEsFirst As Object
Private mEsNext() As Long
Private mEsLDate() As Boolean
Private mEsLAmb() As Boolean
Private mEsKOrd As String
Private mEsReady As Boolean
Private mEsWords As Boolean
Private mEsSon As String
Private mEsBag As String
Private mEsGenel As String
Private mEsKis As String
Private mEsAlDup As Object
Private mEsFoldDup As Object
Private mEsFirm As String
Private mEsIl As String
Private mFixFmt() As String
Private mFixType() As String
Private mFixWhy() As String
Private mFixReason As String
Private mEsPart As Object
Private mEsPartDup As Object
Private mEsPhone As Object
Private mEsPhoneDup As Object
Private mEsLPre() As String
Private mEsCodes As String
Private mEsCodeN As Long
Private mEsOrd As Object
Private mEsOrdDup As Object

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
Private mDene As Boolean ' Otopano_Deneme: sorular sıradaki yanıtla geçer, iletiler Immediate penceresine yazılır
Private mDeneQ As Variant
Private mDeneI As Long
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
Private mFixShown() As String
Private mFixSide() As Long
Private mFixRow() As Long
Private mLogWs As Object
Private mLogTop As Long
Private mLogStamp As String
Private mUndoSheet As Object
Private mUndoN As Long
Private mUndoAddr() As String
Private mUndoF() As Variant
Private mUndoV() As Variant
Private mUndoFmt() As Variant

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

' Gerçek Excel denemesi için: komutu iletişim kutusu açmadan çalıştırır. yanit: soruların yanıtları, ~ ile ayrılır (evet E, hayır H, hücre Sayfa1!A2)
' Immediate penceresinden: Application.Run "'Otopano.xlam'!Otopano_Deneme", "X_BenzersizListe", ""
' "BIRLESTIR": yanit dosya yolları, ~ ile ayrılır; tarar ve ilk sayfaları yeni kitapta birleştirir
Public Sub Otopano_Deneme(ByVal cmd As String, ByVal yanit As String)
    Dim wb As Object, ws As Object, s As String
    On Error GoTo Son
    mDene = True
    mDeneQ = Split(yanit, "~")
    mDeneI = 0
    If cmd = "BIRLESTIR" Then
        BeginWork
        Set wb = Application.Workbooks.Add
        ScanFiles mDeneQ, wb
        MergeAll wb
        EndWork
        For Each ws In wb.Worksheets
            Debug.Print ws.Name
        Next ws
    Else
        RunCommand cmd
    End If
    mDene = False
    Debug.Print cmd & ": bitti"
    Exit Sub
Son:
    ' EndWork hatayı siler
    s = Err.Number & " " & Err.Description
    If cmd = "BIRLESTIR" Then
        EndWork
    End If
    mDene = False
    Debug.Print cmd & ": hata " & s
End Sub
Private Function DeneSira(ByVal prompt As String) As String
    If mDeneI <= UBound(mDeneQ) Then DeneSira = mDeneQ(mDeneI)
    mDeneI = mDeneI + 1
    Debug.Print prompt & " -> " & DeneSira
End Function

Private Function AskCellUI(ByVal prompt As String) As Object
    ' Vazgeçilirse Nothing döner
    Dim r As Object, s As String
    If mDene Then
        s = DeneSira(prompt)
        If Len(s) > 0 Then Set AskCellUI = Application.Range(s).Cells(1, 1)
        Exit Function
    End If
    On Error Resume Next
    Set r = Application.InputBox(prompt:=prompt, Title:="Otoformül", Type:=8)
    On Error GoTo 0
    If r Is Nothing Then Exit Function
    Set AskCellUI = r.Cells(1, 1)
End Function

Private Function AskTextUI(ByVal prompt As String, ByVal defaultText As String, ByRef answer As String) As Boolean
    Dim v As Variant
    If mDene Then
        answer = DeneSira(prompt)
        AskTextUI = True
        Exit Function
    End If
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
    If mDene Then
        AskYesUI = (UCase$(DeneSira(prompt)) = "E")
        Exit Function
    End If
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
    ElseIf mDene Then
        Debug.Print prompt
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
        If t.hdrRow > 0 Then sh.Cells(t.hdrRow, 1).Value = "'" & CStr(t.ws.Cells(t.hdrRow, t.firstCol).Text)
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

Private Function GridOf(ByVal v As Variant) As Variant
    Dim one(1 To 1, 1 To 1) As Variant
    If IsArray(v) Then
        GridOf = v
    Else
        one(1, 1) = v
        GridOf = one
    End If
End Function

' Metni metin olarak yazdırır: başında kesme işareti olmayan "0123" Genel biçimli hücrede 123 sayısına döner
Public Function KeepText(ByRef v As Variant) As Variant
    Dim r As Long, c As Long, w() As Variant
    ' Çağıranın dizisine dokunulmaz: başlıklar yazımdan sonra da okunur
    If IsArray(v) Then
        ReDim w(LBound(v, 1) To UBound(v, 1), LBound(v, 2) To UBound(v, 2))
        For r = LBound(v, 1) To UBound(v, 1)
            For c = LBound(v, 2) To UBound(v, 2)
                w(r, c) = v(r, c)
                If VarType(v(r, c)) = vbString Then
                    ' Hücre en çok 32.767 karakter alır: önekle bir fazla olur, Excel bütün diziyi geri çevirir. Bu boyda yazı sayıya da dönmez
                    If Len(v(r, c)) > 0 And (Len(v(r, c)) < 32767 Or Left$(v(r, c), 1) = "=") Then w(r, c) = "'" & Left$(v(r, c), 32766)
                End If
            Next c
        Next r
        KeepText = w
    ElseIf VarType(v) = vbString Then
        If Len(v) = 0 Or (Len(v) >= 32767 And Left$(v, 1) <> "=") Then KeepText = v Else KeepText = "'" & Left$(v, 32766)
    Else
        KeepText = v
    End If
End Function

' Hücreye yazan tek yer (eşleşme düzeltmesi ve geri alma); sınama burada gerçek Excel'in davranışını taklit eder
Private Sub PutCell(ByVal cellX As Object, ByVal v As Variant, ByVal asFormula As Boolean)
    If asFormula Then
        cellX.Formula = v
    Else
        cellX.Value = v
    End If
End Sub

' Hücreyi eski türü ve biçimiyle geri yazar. kind = "s" metin; değilse sayı, tarih, mantıksal ya da formül.
' Sayı biçimli hücreye yazılan "8690..." metni sayıya, Metin biçimli hücreye yazılan sayı metne döner (gerçek Excel, 28 Aralık 2026);
' bu yüzden değer önce kendi türüne uygun biçimde yazılır, eski biçim sonra verilir. Biçim değişince hücredeki değerin türü değişmez.
Private Sub RestoreCell(ByVal cellX As Object, ByVal kind As String, ByVal oldV As Variant, ByVal fmt As String)
    If kind = "s" Then
        cellX.NumberFormat = "@"
        PutCell cellX, "'" & CStr(oldV), False
    Else
        cellX.NumberFormat = "General"
        PutCell cellX, oldV, (VarType(oldV) = vbString)
    End If
    If Len(fmt) > 0 Then cellX.NumberFormat = fmt
End Sub

Private Function CalcOff() As Long
    On Error Resume Next
    CalcOff = Application.Calculation
    Application.Calculation = -4135
    Application.ScreenUpdating = False
End Function

Private Sub CalcOn(ByVal calcOld As Long)
    On Error Resume Next
    If calcOld <> 0 Then Application.Calculation = calcOld
    Application.ScreenUpdating = True
End Sub

' Sütunun biçimi tekse yazısı, karışıksa her satırınki
Private Function ColFormats(ByVal colRng As Object) As Variant
    Dim v As Variant, a() As String, r As Long, son As Long
    v = colRng.NumberFormat
    If VarType(v) = vbString Then
        If Len(v) > 0 Then
            ColFormats = v
            Exit Function
        End If
    End If
    ' Bütün sütun seçiliyse bir milyon satırın değil, dolu alanın biçimi okunur; okunmayan satır "" kalır
    ReDim a(1 To colRng.Rows.Count)
    son = colRng.Worksheet.UsedRange.Row + colRng.Worksheet.UsedRange.Rows.Count - colRng.Row
    If son > colRng.Rows.Count Then son = colRng.Rows.Count
    For r = 1 To son
        a(r) = CStr(colRng.Cells(r, 1).NumberFormat)
    Next r
    ColFormats = a
End Function

Private Sub PutFormats(ByVal rng As Object, ByVal fmts As Variant)
    Dim c As Long, r As Long, v As Variant
    For c = 1 To rng.Columns.Count
        v = fmts(c)
        If IsArray(v) Then
            For r = 1 To rng.Rows.Count
                If Len(v(r)) > 0 Then
                    If CStr(rng.Cells(r, c).NumberFormat) <> v(r) Then rng.Cells(r, c).NumberFormat = v(r)
                End If
            Next r
        Else
            rng.Columns(c).NumberFormat = v
        End If
    Next c
End Sub

Private Sub SaveUndo(ByVal rng As Object)
    Dim a As Long, c As Long, ar As Object, f() As Variant
    mFixN = 0
    mStepWrote = True
    Set mUndoSheet = rng.Worksheet
    mUndoN = rng.Areas.Count
    ReDim mUndoAddr(1 To mUndoN)
    ReDim mUndoF(1 To mUndoN)
    ReDim mUndoV(1 To mUndoN)
    ReDim mUndoFmt(1 To mUndoN)
    For a = 1 To mUndoN
        Set ar = rng.Areas(a)
        mUndoAddr(a) = ar.Address
        mUndoF(a) = GridOf(ar.Formula)
        mUndoV(a) = GridOf(ar.Value2)
        ReDim f(1 To ar.Columns.Count)
        For c = 1 To ar.Columns.Count
            f(c) = ColFormats(ar.Columns(c))
        Next c
        mUndoFmt(a) = f
    Next a
    On Error Resume Next
    Application.OnUndo "Otoformül işlemini geri al", "'" & ThisWorkbook.Name & "'!Otoformul_GeriAl"
    On Error GoTo 0
End Sub

' Eski içerik topluca yazılır; sonra türü tutmayan hücre (metin "0123" sayıya, metin tarih tarihe dönmüşse) tek tek düzeltilir
Private Sub RestoreArea(ByVal rng As Object, ByVal oldF As Variant, ByVal oldV As Variant, ByVal fmts As Variant)
    Dim nowF As Variant, nowV As Variant, r As Long, c As Long, txt As Boolean, nowTxt As Boolean, bad As Boolean, fm As Variant, one As String
    On Error Resume Next
    PutFormats rng, fmts
    rng.Formula = oldF
    nowF = GridOf(rng.Formula)
    nowV = GridOf(rng.Value2)
    For c = 1 To UBound(oldF, 2)
        fm = fmts(c)
        For r = 1 To UBound(oldF, 1)
            txt = IsTextConst(oldF(r, c), oldV(r, c))
            nowTxt = IsTextConst(nowF(r, c), nowV(r, c))
            bad = (txt <> nowTxt)
            If Not bad Then bad = (CStr(nowF(r, c)) <> CStr(oldF(r, c)))
            If bad Then
                If IsArray(fm) Then one = fm(r) Else one = fm
                RestoreCell rng.Cells(r, c), IIf(txt, "s", "n"), oldF(r, c), one
            End If
        Next r
    Next c
    PutFormats rng, fmts
End Sub

' Hücrede formül ya da sayı değil, yazının kendisi mi duruyor
Private Function IsTextConst(ByVal f As Variant, ByVal v As Variant) As Boolean
    If VarType(v) <> vbString Then Exit Function
    If Len(v) = 0 Then Exit Function
    IsTextConst = (CStr(v) = CStr(f))
End Function

Public Sub Otoformul_GeriAl()
    Dim i As Long, calcOld As Long, done() As Boolean, ar As Object
    If mFixN = 0 And mUndoSheet Is Nothing Then Exit Sub
    calcOld = CalcOff()
    On Error Resume Next
    If mFixN > 0 Then
        ReDim done(1 To mFixN)
        For i = mFixN To 1 Step -1
            Err.Clear
            RestoreCell mFixCells(i), mFixType(i), mFixOld(i), mFixFmt(i)
            done(i) = (Err.Number = 0)
        Next i
        MarkUndone done
        mFixN = 0
    Else
        For i = 1 To mUndoN
            Set ar = Nothing
            Set ar = mUndoSheet.Range(mUndoAddr(i))
            If Not ar Is Nothing Then RestoreArea ar, mUndoF(i), mUndoV(i), mUndoFmt(i)
        Next i
        Set mUndoSheet = Nothing
    End If
    CalcOn calcOld
    On Error GoTo 0
End Sub

' Ctrl+Z'den sonra Eslesme_Degisenler'deki satırlar da "Geri alındı" olur. Sayfa sıralanmış ya da silinmişse yalnız tutan satır işaretlenir.
Private Sub MarkUndone(ByRef done() As Boolean)
    Dim v As Variant, st As Variant, i As Long, n As Long
    On Error GoTo Son
    If mLogWs Is Nothing Then Exit Sub
    n = UBound(done)
    v = GridOf(mLogWs.Range(mLogWs.Cells(mLogTop, 1), mLogWs.Cells(mLogTop + n - 1, 3)).Value)
    st = GridOf(mLogWs.Range(mLogWs.Cells(mLogTop, 8), mLogWs.Cells(mLogTop + n - 1, 8)).Value)
    For i = 1 To n
        If done(i) And CStr(v(i, 1)) = mLogStamp And CStr(v(i, 3)) = mFixCells(i).Address(False, False) Then st(i, 1) = "Geri alındı"
    Next i
    mLogWs.Range(mLogWs.Cells(mLogTop, 8), mLogWs.Cells(mLogTop + n - 1, 8)).Value = st
Son:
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
        cellH.Value = "'" & UniqueHeader(t, header)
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
    If mDene Then Debug.Print m Else MsgBox m, vbExclamation, "Otopano"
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

' Eksi yazılmış sayı: "-250", "250-", "(250)", "[-250]", "-(250)", "'-250". Tire biçimlerinin hepsi eksidir (Word ve PDF'ten
' kopyalanan eksi çoğunlukla kısa ya da uzun çizgidir). İşaret ve parantez anlam taşır, "-250" ile 250 noktalama farkı diye
' kendiliğinden düzeltilmez (27 Aralık 2026). Web'deki eşi: signNeg (fx.js).
Private Function ChKind(ByVal ch As String) As Long
    Select Case AscW(ch) And &HFFFF&
        Case 45, 173, 8208, 8209, 8210, 8211, 8212, 8213, 8722, 65112, 65123, 65293
            ChKind = 1
        Case 32, 160, 8239, 9, 39, 34, 8216, 8217, 8220, 8221
            ChKind = 2
    End Select
End Function

Public Function SignNeg(ByVal v As String) As Boolean
    Dim t As String, a As String, z As String, ch As String, i As Long, neg As Boolean
    SignNeg = False
    t = v
    Do While Len(t) > 0
        a = Left$(t, 1)
        z = Right$(t, 1)
        If ChKind(a) = 2 Then
            t = Mid$(t, 2)
        ElseIf ChKind(z) = 2 Then
            t = Left$(t, Len(t) - 1)
        ElseIf ChKind(a) = 1 Then
            neg = True
            t = Mid$(t, 2)
        ElseIf ChKind(z) = 1 Then
            neg = True
            t = Left$(t, Len(t) - 1)
        ElseIf Len(t) > 2 And ((a = "(" And z = ")") Or (a = "[" And z = "]")) Then
            neg = True
            t = Mid$(t, 2, Len(t) - 2)
        Else
            Exit Do
        End If
    Loop
    If Not neg Or Len(t) = 0 Then Exit Function
    If InStr("0123456789", Left$(t, 1)) = 0 Then Exit Function
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If InStr("0123456789., ", ch) = 0 And AscW(ch) <> 160 And AscW(ch) <> 8239 Then Exit Function
    Next i
    SignNeg = True
End Function

' I, İ, ı, i farkı güvenli mi: Türkçe küçültmede (I=ı, İ=i) ya da düz küçültmede (I=i) aynıysa evet. KIL ile KİL ayrı sözcüktür.
' Bir taraf bütünüyle Türkçe harfsiz yazılmış, öbüründe ç, ğ, ö, ş, ü varsa fark yazım eksiğidir, yine güvenlidir. Web'deki eşi: dotSame (fx.js).
Private Function DotSeq(ByVal s As String, ByVal tr As Boolean, ByRef p As Boolean, ByRef q As Boolean) As String
    Dim i As Long, r As String
    p = False
    q = False
    For i = 1 To Len(s)
        Select Case AscW(Mid$(s, i, 1))
            Case 73
                If tr Then r = r & "1" Else r = r & "0"
            Case 105
                r = r & "0"
            Case 305
                r = r & "1"
                p = True
            Case 304
                If tr Then r = r & "0" Else r = r & "2"
                p = True
            Case 231, 199, 287, 286, 246, 214, 351, 350, 252, 220
                p = True
                q = True
        End Select
    Next i
    DotSeq = r
End Function

Public Function DotSame(ByVal a As String, ByVal b As String) As Boolean
    Dim p1 As Boolean, q1 As Boolean, p2 As Boolean, q2 As Boolean
    a = DropPlaces(a)
    b = DropPlaces(b)
    DotSame = True
    ' ç, ğ, ö, ş, ü farkı ancak bir taraf bütünüyle Türkçe harfsizse yazım eksiğidir: Cagdas Yapi. Ege Yapı ile Eğe Yapı iki ayrı addır
    If BareLetters(a) <> BareLetters(b) Then
        DotSeq a, True, p1, q1
        DotSeq b, True, p2, q2
        DotSame = Not (p1 And p2)
        Exit Function
    End If
    If DotSeq(a, True, p1, q1) = DotSeq(b, True, p2, q2) Then Exit Function
    If DotSeq(a, False, p1, q1) = DotSeq(b, False, p2, q2) Then Exit Function
    DotSame = False
End Function

' Yan yana en az dört harf var mı
Private Function LongWord(ByVal s As String) As Boolean
    Dim i As Long, n As Long
    For i = 1 To Len(s)
        If IsDg(Mid$(s, i, 1)) Then n = 0 Else n = n + 1
        If n >= 4 Then LongWord = True
    Next i
End Function

' Yalnız harfler, küçük, I/İ ayrımı olmadan
Private Function BareLetters(ByVal s As String) As String
    Dim i As Long, c As String, r As String
    s = LCase$(Replace(Replace(s, ChrW$(304), "i"), ChrW$(305), "i"))
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        If UCase$(c) <> c Then r = r & c
    Next i
    BareLetters = r
End Function

' Okurken "farklı yazım" sayılıp tek değere indirilebilir mi: harf farkı güvenli ve anlam taşıyan işaretler aynı. 250 ile -250, C ile C++,
' KIL ile KİL ayrı kalır (27 Aralık 2026). Web'deki eşi: sameSpell
Public Function SameSpell(ByVal a As String, ByVal b As String) As Boolean
    Dim e As Boolean
    e = SignNeg(a)
    If e <> SignNeg(b) Then Exit Function
    If Not DotSame(a, b) Then Exit Function
    SameSpell = (MarkSig(BareNeg(FoldTr(a), e), True) = MarkSig(BareNeg(FoldTr(b), e), True))
End Function

' Yer adları (EsIl) I/İ karşılaştırmasına girmez: ISTANBUL başka bir sözcük olamaz. Web'deki eşi: dropPlaces
Private Function DropPlaces(ByVal s As String) As String
    Dim i As Long, ch As String, cur As String, r As String
    If Len(mEsIl) = 0 Then mEsIl = EsIl()
    s = Replace(s, ChrW$(775), "")
    For i = 1 To Len(s) + 1
        ch = Mid$(s, i, 1)
        If Len(ch) > 0 And InStr("abcdefghijklmnopqrstuvwxyz", FoldTr(ch & "")) > 0 And ch <> " " And Len(FoldTr(ch & "")) = 1 Then
            cur = cur & ch
        Else
            If Len(cur) > 0 Then
                If InStr(mEsIl, "|" & FoldTr(cur) & "|") = 0 Then r = r & cur
                cur = ""
            End If
            r = r & ch
        End If
    Next i
    DropPlaces = r
End Function

' Listede yazımı aynı sayılan iki kayıt tek kayıt mı (ISTANBUL ile istanbul evet, KIL ile KİL hayır). Web'deki eşi: oneRec
Private Function OneRec(ByVal a As String, ByVal b As String) As Boolean
    Dim p As Boolean, q As Boolean, x As String, y As String
    x = LCase$(Replace(Replace(CleanInvisible(a), ChrW$(304), "i"), ChrW$(305), "i"))
    y = LCase$(Replace(Replace(CleanInvisible(b), ChrW$(304), "i"), ChrW$(305), "i"))
    If x <> y Then Exit Function
    OneRec = (DotSeq(a, True, p, q) = DotSeq(b, True, p, q)) Or (DotSeq(a, False, p, q) = DotSeq(b, False, p, q))
End Function

' Anlam taşıyan işaretler (ondalık, kesir, eksi, inç, + % * # & ...), harf ve rakam sırasındaki yeriyle. Kurallar web'deki eşinde: markSig
Private Function MarkSig(ByVal f As String, ByVal yer As Boolean) As String
    Dim i As Long, j As Long, n As Long, q As Long, c As String, p As String, s As String, k As String, m As String, harf As Boolean, r As String
    f = PctNorm(f)
    For i = 1 To Len(f)
        If InStr("abcdefghijklmnopqrstuvwxyz", Mid$(f, i, 1)) > 0 Then harf = True
    Next i
    i = 1
    Do While i <= Len(f)
        c = Mid$(f, i, 1)
        p = ""
        If i > 1 Then p = Mid$(f, i - 1, 1)
        s = Mid$(f, i + 1, 1)
        m = ""
        If InStr("abcdefghijklmnopqrstuvwxyz0123456789", c) > 0 Then
            n = n + 1
        ElseIf c = " " Or c = "_" Or c = ";" Then
            m = ""
        ElseIf ChKind(c) = 1 Then
            j = i + 1
            Do While j <= Len(f)
                k = Mid$(f, j, 1)
                If ChKind(k) = 1 Or (k = " " And n = 0) Then j = j + 1 Else Exit Do
            Loop
            k = Mid$(f, j, 1)
            If (i = 1 Or p = " " Or p = "(" Or p = "[" Or IsPara(p)) And (IsDg(k) Or IsPara(k)) Then m = "-"
            If Len(k) = 0 And IsDg(p) Then m = "-"
            i = j - 1
        ElseIf InStr(ChrW$(34) & "'" & ChrW$(8217) & ChrW$(8220) & ChrW$(8221) & ChrW$(8242) & ChrW$(8243), c) > 0 Then
            If IsDg(p) And q Mod 2 = 0 Then m = "'" Else q = q + 1
        ElseIf c = "." Or c = "," Then
            If IsDg(s) And (IsDg(p) Or i = 1 Or p = " ") Then m = c
        ElseIf c = ":" Then
            If IsDg(p) And IsDg(s) Then m = c
        ElseIf InStr("([)]", c) > 0 Then
            If Not harf Or (n = 0 And IsDg(s)) Then m = "("
        Else
            m = c
        End If
        If Len(m) > 0 Then
            If yer Then r = r & n
            r = r & m & "|"
        End If
        i = i + 1
    Loop
    MarkSig = r
End Function

' İki yanda da eksi olan sayıda eksinin yazımı (-250, (250), 250-) fark sayılmaz: yalnız rakam, nokta, virgül ve boşluk kalır
Private Function BareNeg(ByVal f As String, ByVal eksi As Boolean) As String
    Dim i As Long, r As String
    If Not eksi Then
        BareNeg = f
        Exit Function
    End If
    For i = 1 To Len(f)
        If InStr("0123456789., ", Mid$(f, i, 1)) > 0 Then r = r & Mid$(f, i, 1)
    Next i
    BareNeg = Trim$(r)
End Function

Private Function IsPara(ByVal c As String) As Boolean
    If Len(c) = 1 Then IsPara = (InStr("$" & ChrW$(8364) & ChrW$(8378) & ChrW$(163), c) > 0)
End Function

' Yüzde işareti sayının önünde de arkasında da aynıdır: "%70", "70%", "% 70" -> "70%". Web'deki eşi: pctNorm
Private Function PctNorm(ByVal f As String) As String
    Dim i As Long, j As Long, b As Long, p As String, o As String, r As String
    i = 1
    Do While i <= Len(f)
        If Mid$(f, i, 1) <> "%" Then
            r = r & Mid$(f, i, 1)
        Else
            j = i + 1
            Do While Mid$(f, j, 1) = " "
                j = j + 1
            Loop
            b = j
            Do While j <= Len(f)
                If ChKind(Mid$(f, j, 1)) = 1 Then j = j + 1 Else Exit Do
            Loop
            p = ""
            o = ""
            If i > 1 Then p = Mid$(f, i - 1, 1)
            o = p
            If p = " " And i > 2 Then o = Mid$(f, i - 2, 1)
            If Not IsDg(Mid$(f, j, 1)) Or IsDg(p) Or (IsDg(o) And Mid$(f, i + 1, 1) = " ") Then
                r = r & "%"
            Else
                Do While IsDg(Mid$(f, j, 1)) Or ((Mid$(f, j, 1) = "." Or Mid$(f, j, 1) = ",") And IsDg(Mid$(f, j + 1, 1)))
                    j = j + 1
                Loop
                r = r & Mid$(f, b, j - b) & "%"
                i = j - 1
            End If
        End If
        i = i + 1
    Loop
    PctNorm = r
End Function

' Grup ayırıcısı: 264 06 008 = 264.06.008 = 264-06-008. Tek tür ayırıcı, en az üç grup; kurallar web'deki eşinde: chainOf
Private Function ChainOf(ByVal f As String) As String
    Dim i As Long, n As Long, c As String, cur As String, sep As String, r As String, harf As Boolean, hd As Boolean, ha As Boolean
    For i = 1 To Len(f) + 1
        c = Mid$(f, i, 1)
        If Len(c) > 0 And InStr("abcdefghijklmnopqrstuvwxyz", c) > 0 Then
            cur = cur & c
            ha = True
        ElseIf IsDg(c) Then
            cur = cur & c
            hd = True
        Else
            If Len(cur) = 0 Or (ha And hd) Then Exit Function
            If ha And (n > 0 Or Len(cur) > 4) Then Exit Function
            If n = 0 Then harf = ha
            If n > 0 And harf And Len(cur) < 2 Then Exit Function
            n = n + 1
            r = r & cur & "|"
            cur = ""
            ha = False
            hd = False
            If Len(c) > 0 Then
                If ChKind(c) = 1 Then c = "-"
                If InStr(" .-_", c) = 0 Or (Len(sep) > 0 And sep <> c) Then Exit Function
                sep = c
            End If
        End If
    Next i
    If n >= 3 Then ChainOf = r
End Function

' Kod biçimi: harf ve rakam öbekleri arasında tek ayırıcı, harf öbeği en çok dört harf, en az beş harf ve rakam, üçü rakam.
' dd: iki rakamın arasındaki ayırıcıların yerleri ("|4|9|"), ds: türleri; lp, ls: iki harfin arasındakiler; ek: sondaki harf öbeği. Web'deki eşi: codeShape
Private Function CodeShape(ByVal f As String, ByRef n As Long, ByRef dd As String, ByRef ds As String, ByRef lp As String, ByRef ls As String, ByRef ek As String) As Boolean
    Dim i As Long, c As String, sep As String, son As String, rk As Long
    n = 0
    dd = "|"
    ds = ""
    lp = "|"
    ls = ""
    ek = ""
    For i = 1 To Len(f)
        c = Mid$(f, i, 1)
        If InStr("abcdefghijklmnopqrstuvwxyz0123456789", c) = 0 Then
            If ChKind(c) = 1 Then c = "-"
            If InStr(" .-/\_", c) = 0 Or Len(sep) > 0 Or n = 0 Then Exit Function
            sep = c
        Else
            If Len(sep) > 0 Then
                If IsDg(son) And IsDg(c) Then
                    dd = dd & n & "|"
                    ds = ds & sep
                ElseIf Not IsDg(son) And Not IsDg(c) Then
                    lp = lp & n & "|"
                    ls = ls & sep
                End If
            End If
            If IsDg(c) Then
                If ek = "x" And Len(sep) = 0 And i > 2 Then
                    ' 4x250/75 ölçüdür
                    If IsDg(Mid$(f, i - 2, 1)) Then Exit Function
                End If
                rk = rk + 1
                ek = ""
            Else
                If Len(sep) > 0 Then ek = ""
                ek = ek & c
                If Len(ek) > 4 Then Exit Function
            End If
            n = n + 1
            son = c
            sep = ""
        End If
    Next i
    CodeShape = (Len(sep) = 0 And n >= 5 And rk >= 3)
End Function

' İki kodun farkı yalnız ayırıcının türü ya da olup olmaması mı: TR-31936/L = TR31936L, 2026/90161 = 2026-90161. Ondalık (12.505), ölçü
' (6/9", M10-80) ve tek ayırıcısı düşmüş sayı (202690161) girmez. tur 1: kesin; 2: kesin, yer yerine ayırıcı sayısı (320.6.3215 ile
' 320.06.3215); 3: kesin değil ama aynı kalıp, tek onayda toplanır (202690161 ile 2026/90161). Web'deki eşleri: codeSame, codeNear
Private Function CodeSame(ByVal a As String, ByVal b As String, ByVal tur As Long) As Boolean
    Const UNITS As String = "|mm|cm|dm|m|mt|km|mg|g|gr|kg|ml|cl|l|lt|v|w|kw|a|ah|mah|hz|hp|inc|bar|x|"
    Dim n As Long, n2 As Long, d1 As String, s1 As String, d2 As String, s2 As String, l1 As String, t1 As String, l2 As String, t2 As String, e1 As String, e2 As String
    If Not CodeShape(a, n, d1, s1, l1, t1, e1) Then Exit Function
    If Not CodeShape(b, n2, d2, s2, l2, t2, e2) Then Exit Function
    If InStr(a, " ") > 0 And InStr(b, " ") > 0 Then Exit Function
    If Len(s1) + Len(s2) > 0 And (InStr(UNITS, "|" & e1 & "|") > 0 Or InStr(UNITS, "|" & e2 & "|") > 0) Then Exit Function
    If tur = 3 Then
        If n < 7 Or DotAlone(d1, s1, d2, s2) Or DotAlone(d2, s2, d1, s1) Then Exit Function
        CodeSame = CutsIn(d1 & l1, d2 & l2) Or CutsIn(d2 & l2, d1 & l1)
        Exit Function
    End If
    If Left$(a, 1) = "m" And IsDg(Mid$(a, 2, 1)) And (Not IsDg(Mid$(a, 3, 1)) Or Not IsDg(Mid$(a, 4, 1))) Then
        If n > 3 And IsDigits(AlnumOnly(Mid$(a, 2))) And Len(a) = n + 1 Then Exit Function
    End If
    If InStr(s1, ".") > 0 And (Len(s1) < 2 Or Len(Replace(s1, ".", "")) > 0) Then Exit Function
    If InStr(s2, ".") > 0 And (Len(s2) < 2 Or Len(Replace(s2, ".", "")) > 0) Then Exit Function
    If tur = 2 Then
        CodeSame = (Len(s1) = Len(s2) And Len(t1) = Len(t2))
        Exit Function
    End If
    If Not (CutsIn(l1, l2) Or CutsIn(l2, l1)) Or (Len(t1) <> Len(t2) And InStr(t1 & t2, "/") > 0) Then Exit Function
    CodeSame = (d1 = d2)
    ' Bir yanda hiç ayırıcı yok: en az iki ayırıcı düşmüş ya da harfli kodda nokta olmayan tek ayırıcı (SIP/24/66441 = SIP2466441)
    If Not CodeSame And Len(s1) * Len(s2) = 0 And n > 6 Then CodeSame = Len(s1) + Len(s2) > 1 Or (s1 & s2 <> "." And Not IsDigits(AlnumOnly(a)))
End Function

' Bir yanda rakam arasında nokta var, öbür yanda aynı yerde başka bir ayırıcı yok mu
Private Function DotAlone(ByVal d1 As String, ByVal s1 As String, ByVal d2 As String, ByVal s2 As String) As Boolean
    Dim p As Variant, q As Variant, i As Long, j As Long, v As Boolean
    ' Noktayla başka ayırıcı bir aradaysa (12.50-13.50) ondalık olabilir
    If InStr(s1, ".") > 0 And Len(Replace(s1, ".", "")) > 0 Then DotAlone = True
    p = Split(d1, "|")
    q = Split(d2, "|")
    For i = 1 To Len(s1)
        If Mid$(s1, i, 1) = "." Then
            v = False
            For j = 1 To Len(s2)
                If q(j) = p(i) And Mid$(s2, j, 1) <> "." Then v = True
            Next j
            If Not v Then DotAlone = True
        End If
    Next i
End Function

' Noktayla ayrılmış, harfle başlayan kod: N.36.07, PRD.1443.05. Web'deki eşi: dotCode
Private Function DotCode(ByVal f As String) As Boolean
    Dim p As Variant, i As Long
    p = Split(f, ".")
    If UBound(p) < 2 Then Exit Function
    If Len(p(0)) = 0 Or Len(p(0)) > 4 Then Exit Function
    For i = 1 To Len(p(0))
        If InStr("abcdefghijklmnopqrstuvwxyz", Mid$(p(0), i, 1)) = 0 Then Exit Function
    Next i
    For i = 1 To UBound(p)
        If Not IsDigits(CStr(p(i))) Then Exit Function
    Next i
    DotCode = True
End Function

' Rakamların ayrıldığı yerler; kod biçimindeyse harflerinki de (A-BC123 ile AB-C123). Web'deki eşi: codeCuts
Private Function CodeCuts(ByVal f As String) As String
    Dim n As Long, d As String, s As String, l As String, t As String, e As String
    If CodeShape(f, n, d, s, l, t, e) Then CodeCuts = d & l Else CodeCuts = DigitCuts(f)
End Function

Private Function IsDg(ByVal c As String) As Boolean
    If Len(c) = 1 Then IsDg = (InStr("0123456789", c) > 0)
End Function

' "1 250" gibi üçlü gruplanmış boşluklar atılır. Web'deki eşi: squeeze
Private Function Squeeze(ByVal f As String) As String
    Dim i As Long, j As Long, n As Long, c As String, z As Boolean, at As Boolean, r As String
    For i = 1 To Len(f)
        c = Mid$(f, i, 1)
        at = False
        If c = " " And n > 0 And (z Or n <= 3) Then
            j = i + 1
            Do While IsDg(Mid$(f, j, 1))
                j = j + 1
            Loop
            If j - i - 1 = 3 Then
                z = True
                at = True
            End If
        End If
        If Not at Then
            r = r & c
            If IsDg(c) Then
                n = n + 1
            Else
                n = 0
                z = False
            End If
        End If
    Next i
    Squeeze = r
End Function

' Rakamların arasındaki ayırma yeri aynı mı; kurallar web'deki eşinde: splitSame
Private Function SplitSame(ByVal a As String, ByVal b As String) As Boolean
    Dim x As String, y As String, u As String, v As String, i As Long
    x = DigitCuts(Squeeze(a))
    y = DigitCuts(Squeeze(b))
    SplitSame = True
    If x = y Then Exit Function
    If Len(x) < Len(y) Then
        u = a
        v = b
    Else
        u = b
        v = a
    End If
    SplitSame = False
    If AlnumOnly(u) <> u Then Exit Function
    v = Replace(v, " ", "")
    SplitSame = (AlnumOnly(v) = v)
    For i = 1 To Len(u)
        If Not IsDg(Mid$(u, i, 1)) Then SplitSame = True
    Next i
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

Private Function CellPlain(ByVal v As Variant, ByRef isNum As Boolean, Optional ByRef isDate As Boolean) As String
    ' Boş veya hatalıysa "" döner
    isNum = False
    isDate = False
    If IsError(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDate
            isNum = True
            isDate = True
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
    Dim cap As Long, c As String, f As String, isDate As Boolean, lOrd As String, tut() As Boolean, dser As Long, amb As Boolean, z As String, pre As String, nat As String, pk As String
    Set mEsDate = NewSet()
    Set mEsZero = NewSet()
    Set mEsZeroDup = NewSet()
    Set mEsAlDup = NewSet()
    Set mEsFoldDup = NewSet()
    mEsIl = EsIl()
    Set mEsPart = NewSet()
    Set mEsPartDup = NewSet()
    Set mEsPhone = NewSet()
    Set mEsPhoneDup = NewSet()
    Set mEsOrd = NewSet()
    Set mEsOrdDup = NewSet()
    ReDim mEsLPre(1 To UBound(list, 1))
    mEsCodes = "|"
    mEsCodeN = 0
    For r = 1 To UBound(keys, 1)
        s = CellPlain(keys(r, 1), isNum)
        If Len(s) > 0 Then
            If Len(PhoneOf(s, isNum, pre)) > 0 Then NoteCode pre
        End If
    Next r
    mEsReady = False
    ReDim mEsLDate(1 To UBound(list, 1))
    ReDim mEsLAmb(1 To UBound(list, 1))
    mEsKOrd = ColDateOrder(keys)
    lOrd = ColDateOrder(list)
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
        s = CellPlain(list(r, 1), isNum, isDate)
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
                idx = IndexGet(mFold, f)
                If idx = 0 Then
                    IndexPut mFold, f, nL
                ElseIf Not OneRec(lRaw(idx), s) Then
                    IndexPut mEsFoldDup, f, 1
                End If
                If Len(AlnumOnly(f)) > 0 Then
                    If IndexGet(mAlnum, AlnumOnly(f)) > 0 Then
                        IndexPut mEsAlDup, AlnumOnly(f), 1
                    Else
                        IndexPut mAlnum, AlnumOnly(f), nL
                    End If
                End If
                If Not isNum Then
                    pk = PartKey(s)
                    If Len(pk) > 0 Then
                        If IndexGet(mEsPart, pk) > 0 Then
                            IndexPut mEsPartDup, pk, 1
                        Else
                            IndexPut mEsPart, pk, nL
                        End If
                    End If
                    pk = OrderKey(s)
                    If Len(pk) > 0 Then
                        If IndexGet(mEsOrd, pk) > 0 Then
                            IndexPut mEsOrdDup, pk, 1
                        Else
                            IndexPut mEsOrd, pk, nL
                        End If
                    End If
                End If
                nat = PhoneOf(s, isNum, pre)
                mEsLPre(nL) = "-"
                If Len(nat) > 0 Then
                    mEsLPre(nL) = pre
                    NoteCode pre
                    If IndexGet(mEsPhone, nat) > 0 Then
                        IndexPut mEsPhoneDup, nat, 1
                    Else
                        IndexPut mEsPhone, nat, nL
                    End If
                End If
                amb = False
                dser = ItemDate(s, isNum, isDate, lOrd, amb)
                If dser > 0 Then
                    mEsLDate(nL) = isDate
                    mEsLAmb(nL) = amb
                    IndexPut mEsDate, CStr(dser), nL
                End If
                z = StripZeros(CleanInvisible(s))
                If Len(z) > 0 Then
                    If IndexGet(mEsZero, z) > 0 Then
                        IndexPut mEsZeroDup, z, 1
                    Else
                        IndexPut mEsZero, z, nL
                    End If
                End If
            End If
        End If
    Next r
    cap = 16
    ReDim items(1 To cap)
    ReDim tut(0 To nL)
    For r = 1 To UBound(keys, 1)
        s = CellPlain(keys(r, 1), isNum, isDate)
        If Len(s) > 0 Then
            tagK = IIf(isNum, "n:", "s:") & LCase$(s)
            idx = IndexGet(mExact, tagK)
            If idx > 0 Then
                tut(idx) = True
            Else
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
                    items(n).KeyIsDate = isDate
                    items(n).Cnt = 1
                    ClassifyOne items(n), lRaw, lNum, lFold, nL, mClean, mPlain, mFold, mAlnum
                End If
            End If
        End If
    Next r
    KeyClash keys, items, n
    ZeroClash keys, items, n, lRaw, nL
    SideFix keys, list, items, n, mExact, tut, nL, lOrd
    DiagnoseKeys = n
End Function

' Hangi taraf değişir? Bu tablodaki değer şu an eşleşmediği için onu listedeki gibi yazmak hiçbir satırı bozmaz. Listeyi değiştirmek, o liste
' değerini kullanan başka satır varsa onları bozar (gerçek Excel, 28 Aralık 2026: barkodun yarısı sayı yarısı metin; liste sayıya çevrilince metin
' olan 50.141 satır eşleşmez oldu). Kural: liste değeri şu an bir satırla eşleşiyorsa ya da iki ayrı değer aynı liste değerine bakıyorsa bu tablo
' değişir. Tür farkında (sayı, metin, tarih) karışık olan taraf düzelir: bu tablo karışıksa bu tablo; yalnız liste karışıksa ve aykırı olan
' azınlıktaysa liste. Web'deki eşi: sideFix
Private Sub SideFix(ByRef keys As Variant, ByRef list As Variant, ByRef items() As MisItem, ByVal n As Long, ByVal mExact As Object, ByRef tut() As Boolean, ByVal nL As Long, ByVal lOrd As String)
    Dim bak() As Long, i As Long, x As Long, k As Long, bos As Boolean, tur As Boolean, tarih As Boolean, sayildi(0 To 1) As Boolean
    Dim kN(0 To 1) As Long, kM(0 To 1) As Long, lN(0 To 1) As Long, lM(0 To 1) As Long, azinlik As Boolean
    If n = 0 Then Exit Sub
    ReDim bak(0 To nL)
    For i = 1 To n
        If items(i).Reason <> "Listede yok" Then
            x = IndexGet(mExact, IIf(items(i).ListIsNum, "n:", "s:") & LCase$(items(i).ListRaw))
            If bak(x) = 0 Then
                bak(x) = i
            ElseIf bak(x) > 0 Then
                k = bak(x)
                If items(k).KeyIsNum <> items(i).KeyIsNum Or LCase$(items(k).KeyRaw) <> LCase$(items(i).KeyRaw) Then bak(x) = -1
            End If
        End If
    Next i
    For i = 1 To n
        If items(i).Reason <> "Listede yok" Then
            x = IndexGet(mExact, IIf(items(i).ListIsNum, "n:", "s:") & LCase$(items(i).ListRaw))
            bos = (Not tut(x)) And (bak(x) > 0)
            tarih = (items(i).Reason = "Tarih farklı yazılmış")
            tur = (tarih Or items(i).Reason = "Sayı metin olarak kayıtlı") And (items(i).KeyIsNum <> items(i).ListIsNum)
            k = IIf(tarih, 1, 0)
            If tur And bos And Not sayildi(k) Then
                sayildi(k) = True
                CountKinds keys, tarih, mEsKOrd, kN(k), kM(k)
                CountKinds list, tarih, lOrd, lN(k), lM(k)
            End If
            If Not items(i).FixKey Then
                If Not bos Then
                    items(i).FixKey = True
                ElseIf tur And kN(k) > 0 And kM(k) > 0 Then
                    items(i).FixKey = True
                End If
            ElseIf tur And bos And items(i).Safe Then
                azinlik = IIf(items(i).ListIsNum, lN(k) < lM(k), lM(k) < lN(k))
                If azinlik And lN(k) > 0 And lM(k) > 0 And Not (kN(k) > 0 And kM(k) > 0) Then
                    If items(i).KeyIsNum Or CleanInvisible(items(i).KeyRaw) = items(i).KeyRaw Then items(i).FixKey = False
                End If
            End If
        End If
    Next i
End Sub

' Sütunda kaç hücre gerçek sayı (tarih = True: gerçek tarih), kaçı aynı şeyin metin yazımı
Private Sub CountKinds(ByRef arr As Variant, ByVal tarih As Boolean, ByVal ord As String, ByRef nSayi As Long, ByRef nMetin As Long)
    Dim r As Long, s As String, isNum As Boolean, isDate As Boolean, amb As Boolean
    For r = 1 To UBound(arr, 1)
        s = CellPlain(arr(r, 1), isNum, isDate)
        If Len(s) > 0 Then
            If isNum Then
                If isDate = tarih Then nSayi = nSayi + 1
            ElseIf tarih Then
                If DateTextSerial(s, ord, amb) > 0 Then nMetin = nMetin + 1
            ElseIf NumText(CleanInvisible(s)) Then
                nMetin = nMetin + 1
            End If
        End If
    Next r
End Sub

Private Function NumText(ByVal s As String) As Boolean
    Dim p As Long
    If Left$(s, 1) = "-" Then s = Mid$(s, 2)
    p = InStr(s, ".")
    If p = 0 Then p = InStr(s, ",")
    If p = 0 Then
        NumText = IsDigits(s)
    ElseIf IsDigits(Left$(s, p - 1)) Then
        NumText = IsDigits(Mid$(s, p + 1))
    End If
End Function

' Bu tabloda (listede bulunanlar dahil) aynı harf ve rakamların iki ayrı gruplanışı varsa (1-2-34 ile 12-3-4, listede 1234) hangisinin
' doğru olduğu bilinemez; sorulur. Web'deki eşi: diagnose'un son bölümü
Private Sub KeyClash(ByRef keys As Variant, ByRef items() As MisItem, ByVal n As Long)
    Dim gr As Object, gor As Object, cak() As Boolean, yer() As String, i As Long, k As Long, f As String, z As String, s As String, isNum As Boolean, p As Variant, q As Long
    Set gr = NewSet()
    Set gor = NewSet()
    For i = 1 To n
        If items(i).Reason = "Noktalama farkı" And SignNeg(items(i).KeyRaw) = SignNeg(items(i).ListRaw) Then
            IndexPut gr, AlnumOnly(FoldTr(items(i).KeyRaw)), i
            k = k + 1
        End If
    Next i
    If k = 0 Then Exit Sub
    ReDim cak(1 To n)
    ReDim yer(1 To n)
    For i = 1 To UBound(keys, 1)
        s = CellPlain(keys(i, 1), isNum)
        If Len(s) > 0 And Not isNum Then
            If IndexGet(gor, s) = 0 Then
                IndexPut gor, s, 1
                f = FoldTr(s)
                k = IndexGet(gr, AlnumOnly(f))
                If k > 0 Then
                    z = CodeCuts(f)
                    p = Split(yer(k), ";")
                    For q = 0 To UBound(p) - 1
                        If Not (CutsIn(CStr(p(q)), z) Or CutsIn(z, CStr(p(q)))) Then cak(k) = True
                    Next q
                    yer(k) = yer(k) & z & ";"
                End If
            End If
        End If
    Next i
    For i = 1 To n
        If items(i).Reason = "Noktalama farkı" And SignNeg(items(i).KeyRaw) = SignNeg(items(i).ListRaw) Then
            If cak(IndexGet(gr, AlnumOnly(FoldTr(items(i).KeyRaw)))) Then
                items(i).Safe = False
                items(i).Detail = "Birden fazla benzer değer var. Önerileni kontrol et."
            End If
        End If
    Next i
End Sub

' Düşen sıfır: iki yazım (320.6.3215 ve 320.06.3215) bu tabloda birlikte duruyorsa iki ayrı kod olabilir; tek toplu onayla sorulur.
' Web'deki eşi: diagnose'un son bölümü
Private Sub ZeroClash(ByRef keys As Variant, ByRef items() As MisItem, ByVal n As Long, ByRef lRaw() As String, ByVal nL As Long)
    Dim gr As Object, ilk() As String, cak() As Boolean, i As Long, k As Long, s As String, isNum As Boolean, z As String, gM As Object, gN() As Long, gW() As String
    Set gr = NewSet()
    For i = 1 To n
        If items(i).Safe And items(i).Reason = "Baştaki sıfır eksik" Then
            IndexPut gr, ZeroKey(items(i).KeyRaw), i
            k = 1
        End If
    Next i
    If k = 0 Then Exit Sub
    ReDim ilk(1 To n)
    ReDim cak(1 To n)
    For i = 1 To UBound(keys, 1)
        s = CellPlain(keys(i, 1), isNum)
        If Len(s) > 0 Then
            z = ZeroKey(s)
            If Len(z) > 0 Then
                k = IndexGet(gr, z)
                If k > 0 Then
                    z = AlnumOnly(FoldTr(s))
                    If Len(ilk(k)) = 0 Then ilk(k) = z
                    If ilk(k) <> z Then cak(k) = True
                End If
            End If
        End If
    Next i
    For i = 1 To n
        If items(i).Safe And items(i).Reason = "Baştaki sıfır eksik" Then
            If cak(IndexGet(gr, ZeroKey(items(i).KeyRaw))) Then
                If gM Is Nothing Then CodeWidthMap lRaw, nL, gM, gN, gW
                If Not WidthFixed(items(i).KeyRaw, items(i).ListRaw, gM, gN, gW) Then
                    items(i).Safe = False
                    items(i).Detail = "Sıfırlı ve sıfırsız yazım bu tabloda birlikte geçiyor; iki ayrı kod olabilir. Önerileni kontrol et."
                End If
            End If
        End If
    Next i
End Sub

' Kodun kalıbı (harf ve rakam öbeklerinin sırası) ve w: öbeklerin uzunluğu. 320.06.3215: "999", "3,2,4"
Private Function CodeWidths(ByVal s As String, ByRef w As String) As String
    Dim f As String, i As Long, t As String, son As String, n As Long
    f = FoldTr(s)
    w = ""
    For i = 1 To Len(f) + 1
        t = Mid$(f, i, 1)
        If Len(t) = 0 Then
            t = ""
        ElseIf IsDg(t) Then
            t = "9"
        ElseIf InStr("abcdefghijklmnopqrstuvwxyz", t) > 0 Then
            t = "a"
        Else
            t = ""
        End If
        If t <> son And n > 0 Then
            If Len(w) > 0 Then w = w & ","
            w = w & n
            n = 0
        End If
        If Len(t) > 0 Then
            If n = 0 Then CodeWidths = CodeWidths & t
            n = n + 1
        End If
        son = t
    Next i
End Function

' Listedeki her kalıbın kod sayısı ve öbek uzunlukları; uzunluğu değişen öbek -1 olur
Private Sub CodeWidthMap(ByRef lRaw() As String, ByVal nL As Long, ByRef gM As Object, ByRef gN() As Long, ByRef gW() As String)
    Dim i As Long, j As Long, k As Long, nG As Long, z As String, w As String, a As Variant, b As Variant
    Set gM = NewSet()
    ReDim gN(1 To nL)
    ReDim gW(1 To nL)
    For i = 1 To nL
        z = CodeWidths(lRaw(i), w)
        If Len(z) > 0 Then
            k = IndexGet(gM, z)
            If k = 0 Then
                nG = nG + 1
                k = nG
                IndexPut gM, z, k
                gW(k) = w
            ElseIf gW(k) <> w Then
                a = Split(gW(k), ",")
                b = Split(w, ",")
                For j = 0 To UBound(a)
                    If a(j) <> b(j) Then a(j) = "-1"
                Next j
                gW(k) = Join(a, ",")
            End If
            gN(k) = gN(k) + 1
        End If
    Next i
End Sub

' Farklı olan öbek, listede aynı kalıptaki en az 20 kodun hepsinde aynı uzunlukta mı. Web'deki eşi: widthFixed
Private Function WidthFixed(ByVal x As String, ByVal y As String, ByVal gM As Object, ByRef gN() As Long, ByRef gW() As String) As Boolean
    Dim z As String, w1 As String, w2 As String, k As Long, j As Long, a As Variant, b As Variant, g As Variant
    z = CodeWidths(x, w1)
    If z <> CodeWidths(y, w2) Or Len(z) = 0 Then Exit Function
    k = IndexGet(gM, z)
    If k = 0 Then Exit Function
    If gN(k) < 20 Then Exit Function
    a = Split(w1, ",")
    b = Split(w2, ",")
    g = Split(gW(k), ",")
    For j = 0 To UBound(a)
        If a(j) <> b(j) And g(j) = "-1" Then Exit Function
    Next j
    WidthFixed = True
End Function

Private Function ZeroKey(ByVal s As String) As String
    ZeroKey = StripZeros(CleanInvisible(s))
    If Len(ZeroKey) = 0 Then ZeroKey = PartKey(s)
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
    dst.KeyIsDate = src.KeyIsDate
    dst.ListIsDate = src.ListIsDate
End Sub

Private Sub SetMatch(ByRef it As MisItem, ByVal idx As Long, ByRef lRaw() As String, ByRef lNum() As Boolean)
    it.ListRaw = lRaw(idx)
    it.ListIsNum = lNum(idx)
    it.ListIsDate = mEsLDate(idx)
End Sub


' ---------- Tarih, baştaki sıfır, ek ve kısaltma (tarayıcıda aynı kurallar: fx.js classifyExtra, classifyNames; ortak sınama html/test/eslesme) ----------

Private Function IsDigits(ByVal s As String) As Boolean
    Dim i As Long, ch As String
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr("0123456789", ch) = 0 Then Exit Function
    Next i
    IsDigits = True
End Function

Private Function StripZeros(ByVal c As String) As String
    If Not IsDigits(c) Then Exit Function
    Do While Len(c) > 1 And Left$(c, 1) = "0"
        c = Mid$(c, 2)
    Loop
    StripZeros = c
End Function

Public Function ShowDate(ByVal serial As Long) As String
    Dim d As Date
    d = CDate(serial)
    ShowDate = Right$("0" & Day(d), 2) & "." & Right$("0" & Month(d), 2) & "." & Year(d)
End Function

Private Function ShowRaw(ByVal raw As String, ByVal isDate As Boolean) As String
    ShowRaw = raw
    If Not isDate Then Exit Function
    On Error Resume Next
    If CDbl(raw) = Int(CDbl(raw)) Then ShowRaw = ShowDate(CLng(CDbl(raw)))
End Function

' Metin olarak yazılmış tarihin üç parçası: 1.1.2026, 01/01/26, 2026-01-01 (sonundaki 00:00 atılır)
Private Function DateParts(ByVal s As String, ByRef p1 As String, ByRef p2 As String, ByRef p3 As String, ByRef sep As String) As Boolean
    Dim c As String, i As Long, j As Long
    c = CleanInvisible(s)
    If Right$(c, 9) = " 00:00:00" Then
        c = Left$(c, Len(c) - 9)
    ElseIf Right$(c, 8) = " 0:00:00" Then
        c = Left$(c, Len(c) - 8)
    ElseIf Right$(c, 6) = " 00:00" Then
        c = Left$(c, Len(c) - 6)
    ElseIf Right$(c, 5) = " 0:00" Then
        c = Left$(c, Len(c) - 5)
    End If
    If Len(c) < 5 Or Len(c) > 10 Then Exit Function
    For i = 1 To Len(c)
        If InStr("0123456789", Mid$(c, i, 1)) = 0 Then Exit For
    Next i
    If i < 2 Or i > 5 Then Exit Function
    sep = Mid$(c, i, 1)
    If InStr("./-", sep) = 0 Then Exit Function
    j = InStr(i + 1, c, sep)
    If j = 0 Then Exit Function
    p1 = Left$(c, i - 1)
    p2 = Mid$(c, i + 1, j - i - 1)
    p3 = Mid$(c, j + 1)
    If Not IsDigits(p1) Or Not IsDigits(p2) Or Not IsDigits(p3) Then Exit Function
    If Len(p2) > 2 Or Len(p3) > 4 Then Exit Function
    DateParts = True
End Function

' Noktalı yazım gün-ay'dır. Eğik çizgi ve tirede sıra sütundan anlaşılır (order); anlaşılamıyorsa gün-ay denenir, amb = True
Private Function DateTextSerial(ByVal s As String, ByVal order As String, ByRef amb As Boolean) As Long
    Dim p1 As String, p2 As String, p3 As String, sep As String, a As Long, b As Long, y As Long, mo As Long, d As Long
    If Not DateParts(s, p1, p2, p3, sep) Then Exit Function
    a = CLng(p1)
    b = CLng(p2)
    y = CLng(p3)
    If Len(p1) > 2 Then
        If Len(p1) <> 4 Or Len(p3) > 2 Then Exit Function
        y = a
        mo = b
        d = CLng(p3)
    Else
        If Len(p3) <> 2 And Len(p3) <> 4 Then Exit Function
        If Len(p3) = 2 Then
            If y < 30 Then y = y + 2000 Else y = y + 1900
        End If
        d = a
        mo = b
        If sep <> "." Then
            If order = "mdy" Or (order <> "dmy" And b > 12 And a <= 12) Then
                mo = a
                d = b
            ElseIf order <> "dmy" And a <= 12 And b <= 12 And a <> b Then
                amb = True
            End If
        End If
    End If
    If y < 1900 Or y > 9999 Or mo < 1 Or mo > 12 Or d < 1 Or d > 31 Then Exit Function
    If d > Day(DateSerial(y, mo + 1, 0)) Then Exit Function
    DateTextSerial = CLng(CDbl(DateSerial(y, mo, d)))
End Function

Private Function ColDateOrder(ByRef arr As Variant) As String
    Dim r As Long, p1 As String, p2 As String, p3 As String, sep As String, dmy As Boolean, mdy As Boolean
    For r = 1 To UBound(arr, 1)
        If VarType(arr(r, 1)) = vbString Then
            If DateParts(CStr(arr(r, 1)), p1, p2, p3, sep) Then
                If sep <> "." And Len(p1) <= 2 Then
                    If CLng(p1) > 12 Then dmy = True
                    If CLng(p2) > 12 Then mdy = True
                End If
            End If
        End If
    Next r
    If dmy = mdy Then
        ColDateOrder = "?"
    ElseIf dmy Then
        ColDateOrder = "dmy"
    Else
        ColDateOrder = "mdy"
    End If
End Function

Private Function ItemDate(ByVal raw As String, ByVal isNum As Boolean, ByVal isDate As Boolean, ByVal order As String, ByRef amb As Boolean) As Long
    Dim d As Double
    If isNum Then
        If Not isDate Then Exit Function
        d = CDbl(raw)
        If d = Int(d) And d > 0 And d < 2958466 Then ItemDate = CLng(d)
    Else
        ItemDate = DateTextSerial(raw, order, amb)
    End If
End Function

Private Function ClassifyExtra(ByRef it As MisItem, ByRef lRaw() As String, ByRef lNum() As Boolean) As Boolean
    Dim ks As Long, amb As Boolean, idx As Long, c As String, z As String, nat As String, pre As String, lp As String, tek As Boolean, kod As Boolean
    ' Tarih: aynı gün, biri metin ya da yazımı farklı
    ks = ItemDate(it.KeyRaw, it.KeyIsNum, it.KeyIsDate, mEsKOrd, amb)
    If ks > 0 Then
        idx = IndexGet(mEsDate, CStr(ks))
        If idx > 0 Then
            SetMatch it, idx, lRaw, lNum
            it.Reason = "Tarih farklı yazılmış"
            it.Safe = Not (amb Or mEsLAmb(idx))
            If it.KeyIsNum Then
                it.FixKey = False
                it.Detail = "Listedeki tarih metin olarak yazılmış, bu tablodaki gerçek tarih."
            ElseIf it.ListIsDate Then
                it.FixKey = True
                it.Detail = "Bu tablodaki tarih metin olarak yazılmış, listedeki gerçek tarih."
            Else
                it.FixKey = True
                it.Detail = "Aynı gün, yazımı farklı."
            End If
            If Not it.Safe Then it.Detail = it.Detail & " Gün ile ay yer değiştirmiş olabilir. Önerileni kontrol et."
            ClassifyExtra = True
            Exit Function
        End If
        If it.KeyIsNum Then Exit Function
    End If
    ' Baştaki sıfır: iki taraf da yalnız rakam, sıfırlar atılınca aynı
    c = CleanInvisible(it.KeyRaw)
    z = StripZeros(c)
    If Len(z) > 0 Then
        idx = IndexGet(mEsZero, z)
        If idx > 0 Then
            If CleanInvisible(lRaw(idx)) <> c Then
                SetMatch it, idx, lRaw, lNum
                it.Reason = "Baştaki sıfır eksik"
                it.Safe = (IndexGet(mEsZeroDup, z) = 0)
                it.FixKey = (Len(c) < Len(CleanInvisible(lRaw(idx))))
                If it.FixKey Then
                    it.Detail = "Bu tablodaki değerde baştaki sıfır yok."
                Else
                    it.Detail = "Listedeki değerde baştaki sıfır yok."
                End If
                If Not it.Safe Then it.Detail = it.Detail & " Listede buna uyan birden fazla değer var. Önerileni kontrol et."
                ClassifyExtra = True
                Exit Function
            End If
        End If
    End If
    ' Telefon: son 10 hane aynı, önek ya da işaretler farklı
    nat = PhoneOf(it.KeyRaw, it.KeyIsNum, pre)
    If Len(nat) > 0 Then
        idx = IndexGet(mEsPhone, nat)
        If idx > 0 Then
            lp = mEsLPre(idx)
            If (lp <> pre Or Not it.KeyIsNum) And Not (Left$(lp, 1) = "+" And Left$(pre, 1) = "+" And lp <> pre) And lRaw(idx) <> it.KeyRaw Then
                tek = (IndexGet(mEsPhoneDup, nat) = 0)
                kod = ((lp = "" Or lp = "0") And (pre = "" Or pre = "0")) Or mEsCodeN = 1
                SetMatch it, idx, lRaw, lNum
                it.Reason = "Telefon farklı yazılmış"
                it.FixKey = True
                it.Safe = tek And kod
                it.Detail = "Aynı numara, yazımı farklı."
                If Not tek Then
                    it.Detail = it.Detail & " Listede buna uyan birden fazla değer var. Önerileni kontrol et."
                ElseIf Not kod Then
                    it.Detail = it.Detail & " Ülke kodu farklı olabilir. Önerileni kontrol et."
                End If
                ClassifyExtra = True
            End If
        End If
    End If
End Function

Private Sub NoteCode(ByVal pre As String)
    If Left$(pre, 1) <> "+" Then Exit Sub
    If InStr(mEsCodes, "|" & pre & "|") > 0 Then Exit Sub
    mEsCodes = mEsCodes & pre & "|"
    mEsCodeN = mEsCodeN + 1
End Sub

' İşaretler atılınca oluşan yazıda, iki rakamın arasına işaret düşen yerler: A-1-23 -> |2|, A-12-3 -> |3|
Private Function DigitCuts(ByVal f As String) As String
    Dim i As Long, ch As String, n As Long, sep As Boolean, last As String, r As String
    r = "|"
    For i = 1 To Len(f)
        ch = Mid$(f, i, 1)
        If InStr("abcdefghijklmnopqrstuvwxyz0123456789", ch) > 0 Then
            If sep And n > 0 Then
                If InStr("0123456789", last) > 0 And InStr("0123456789", ch) > 0 Then r = r & n & "|"
            End If
            n = n + 1
            last = ch
            sep = False
        Else
            sep = True
        End If
    Next i
    DigitCuts = r
End Function

Private Function CutsIn(ByVal a As String, ByVal b As String) As Boolean
    Dim p As Variant, i As Long
    p = Split(a, "|")
    For i = 0 To UBound(p)
        If Len(p(i)) > 0 Then
            If InStr(b, "|" & p(i) & "|") = 0 Then Exit Function
        End If
    Next i
    CutsIn = True
End Function

' Harf ve rakam öbekleri, rakam öbeklerinde baştaki sıfır atılmış: A-01-03 ve A-1-3 -> a|1|3
Private Function PartKey(ByVal s As String) As String
    Dim f As String, i As Long, ch As String, cur As String, curDig As Boolean, isD As Boolean, isA As Boolean, n As Long, anyDig As Boolean, r As String
    f = FoldTr(s)
    For i = 1 To Len(f) + 1
        ch = Mid$(f, i, 1)
        isD = (Len(ch) > 0 And InStr("0123456789", ch) > 0)
        isA = (Len(ch) > 0 And InStr("abcdefghijklmnopqrstuvwxyz", ch) > 0)
        If Len(cur) > 0 And ((Not isD And Not isA) Or (isD <> curDig)) Then
            If curDig Then
                anyDig = True
                Do While Len(cur) > 1 And Left$(cur, 1) = "0"
                    cur = Mid$(cur, 2)
                Loop
            End If
            n = n + 1
            If n > 1 Then r = r & "|"
            r = r & cur
            cur = ""
        End If
        If isD Or isA Then
            If Len(cur) = 0 Then curDig = isD
            cur = cur & ch
        End If
    Next i
    If n >= 2 And anyDig Then PartKey = r
End Function

' Telefon: son 10 hane döner, pre önektir ("", "0" ya da "+90"). Ülke kodu yalnız + ya da 00 ile yazılmışsa tanınır
Private Function PhoneOf(ByVal raw As String, ByVal isNum As Boolean, ByRef pre As String) As String
    Dim c As String, d As String, i As Long, ch As String, plus As Boolean
    pre = ""
    If isNum Then
        If Len(raw) = 10 And IsDigits(raw) Then PhoneOf = raw
        Exit Function
    End If
    c = CleanInvisible(raw)
    If Len(c) = 0 Then Exit Function
    For i = 1 To Len(c)
        ch = Mid$(c, i, 1)
        If InStr("0123456789", ch) > 0 Then
            d = d & ch
        ElseIf ch = "+" Then
            If i > 1 Then Exit Function
            plus = True
        ElseIf InStr(" ()-./", ch) = 0 Then
            Exit Function
        End If
    Next i
    If Not plus And Left$(d, 2) = "00" Then
        plus = True
        d = Mid$(d, 3)
    End If
    If plus Then
        If Len(d) < 11 Or Len(d) > 13 Then Exit Function
        pre = "+" & Left$(d, Len(d) - 10)
        d = Right$(d, 10)
    ElseIf Len(d) = 11 And Left$(d, 1) = "0" Then
        pre = "0"
        d = Mid$(d, 2)
    ElseIf Len(d) <> 10 Then
        Exit Function
    End If
    If Left$(d, 1) = "0" Then
        pre = ""
        Exit Function
    End If
    PhoneOf = d
End Function

' Aynı sözcükler başka sırada: yalnız harften oluşan en az iki sözcük (YILMAZ, Ayşe <-> Ayşe Yılmaz)
Private Function OrderKey(ByVal s As String) As String
    Dim f As String, i As Long, j As Long, ch As String, cur As String, w() As String, n As Long, tmp As String, r As String
    f = FoldTr(s)
    ReDim w(1 To Len(f) + 1)
    For i = 1 To Len(f) + 1
        ch = Mid$(f, i, 1)
        If Len(ch) > 0 And InStr("0123456789", ch) > 0 Then Exit Function
        If Len(ch) > 0 And InStr("abcdefghijklmnopqrstuvwxyz", ch) > 0 Then
            cur = cur & ch
        ElseIf Len(cur) > 0 Then
            n = n + 1
            w(n) = cur
            cur = ""
        End If
    Next i
    If n < 2 Then Exit Function
    For i = 2 To n
        tmp = w(i)
        j = i - 1
        Do While j >= 1
            If StrComp(w(j), tmp, vbBinaryCompare) <= 0 Then Exit Do
            w(j + 1) = w(j)
            j = j - 1
        Loop
        w(j + 1) = tmp
    Next i
    For i = 1 To n
        If i > 1 Then r = r & " "
        r = r & w(i)
    Next i
    OrderKey = r
End Function

' Ad belirteçleri: harf ve rakam öbekleri, noktayla bitenler işaretli; tek harfler birleşir (A.Ş. -> as);
' bağlaçlar atılır, sondaki şirket türü ekleri atılır
Private Function EsTokens(ByVal s As String, ByRef tok() As String, ByRef dot() As Boolean) As Long
    Dim f As String, i As Long, ch As String, cur As String, n As Long, m As Long, isOne As Boolean, one() As Boolean
    If Not mEsWords Then
        mEsSon = EsSon()
        mEsBag = EsBag()
        mEsGenel = EsGenel()
        mEsKis = EsKis()
        mEsWords = True
    End If
    f = FoldTr(s)
    ReDim tok(1 To Len(f) + 1)
    ReDim dot(1 To Len(f) + 1)
    ReDim one(1 To Len(f) + 1)
    For i = 1 To Len(f) + 1
        ch = Mid$(f, i, 1)
        If Len(ch) > 0 And InStr("abcdefghijklmnopqrstuvwxyz0123456789", ch) > 0 Then
            cur = cur & ch
        ElseIf Len(cur) > 0 Then
            isOne = (Len(cur) = 1 And InStr("0123456789", cur) = 0)
            If n > 0 And isOne Then
                If one(n) Then
                    tok(n) = tok(n) & cur
                    dot(n) = True
                    cur = ""
                End If
            End If
            If Len(cur) > 0 Then
                n = n + 1
                tok(n) = cur
                dot(n) = (ch = ".")
                one(n) = isOne
                cur = ""
            End If
        End If
    Next i
    For i = 1 To n
        If i = 1 Or InStr(mEsBag, "|" & tok(i) & "|") = 0 Then
            m = m + 1
            tok(m) = tok(i)
            dot(m) = dot(i)
        End If
    Next i
    mEsFirm = "|"
    Do While m > 1
        If InStr(mEsSon, "|" & tok(m) & "|") = 0 Then Exit Do
        Select Case tok(m)
            Case "sirket", "sirketi", "co", "company"
            Case "anonim": mEsFirm = mEsFirm & "as|"
            Case "limited", "sti", "ls": mEsFirm = mEsFirm & "ltd|"
            Case "incorporated": mEsFirm = mEsFirm & "inc|"
            Case "corporation": mEsFirm = mEsFirm & "corp|"
            Case "kollektif": mEsFirm = mEsFirm & "koll|"
            Case "komandit": mEsFirm = mEsFirm & "kom|"
            Case "unlimited": mEsFirm = mEsFirm & "unltd|"
            Case Else: mEsFirm = mEsFirm & tok(m) & "|"
        End Select
        m = m - 1
    Loop
    EsTokens = m
End Function

' Şirket türü farklı mı: A.Ş. ile Ltd. Şti. iki ayrı şirkettir; tür yalnız bir yanda yazılıysa fark sayılmaz. Web'deki eşi: firmDiff
Private Function FirmDiff(ByVal a As String, ByVal b As String) As Boolean
    Dim t() As String, d() As Boolean, x As String, p As Variant, i As Long
    i = EsTokens(a, t, d)
    x = mEsFirm
    i = EsTokens(b, t, d)
    If Len(x) < 2 Or Len(mEsFirm) < 2 Then Exit Function
    p = Split(x, "|")
    For i = 1 To UBound(p) - 1
        If InStr(mEsFirm, "|" & p(i) & "|") > 0 Then Exit Function
    Next i
    FirmDiff = True
End Function

Private Function SoftTokens(ByRef tok() As String, ByRef dot() As Boolean, ByVal n As Long, ByRef tok2() As String, ByRef dot2() As Boolean) As Long
    Dim i As Long, m As Long
    ReDim tok2(1 To n + 1)
    ReDim dot2(1 To n + 1)
    For i = 1 To n
        If i = 1 Or InStr(mEsGenel, "|" & tok(i) & "|") = 0 Then
            m = m + 1
            tok2(m) = tok(i)
            dot2(m) = dot(i)
        End If
    Next i
    SoftTokens = m
End Function

' Kısaltma mı: noktayla bitiyorsa harfleri sırayla karşı sözcükte geçmeli (Müh. -> Mühendislik, Ürn. -> Ürünleri);
' noktasızsa sözlükte olmalı ve karşı sözcük sözlükteki karşılığıyla başlamalı (TIC -> Ticaret; TEL -> Tekstil olmaz)
Private Function AbbrevOf(ByVal x As String, ByVal xDot As Boolean, ByVal y As String) As Boolean
    Dim i As Long, j As Long, p As Long, q As Long, parts As Variant
    If Len(x) < 2 Or Len(x) >= Len(y) Then Exit Function
    If Left$(x, 1) <> Left$(y, 1) Then Exit Function
    For i = 1 To Len(x)
        If InStr("0123456789", Mid$(x, i, 1)) > 0 Then Exit Function
    Next i
    If Not xDot Then
        p = InStr(mEsKis, "|" & x & "=")
        If p = 0 Then Exit Function
        p = p + Len(x) + 2
        q = InStr(p, mEsKis, "|")
        parts = Split(Mid$(mEsKis, p, q - p), ",")
        For i = 0 To UBound(parts)
            If Left$(y, Len(parts(i))) = parts(i) Then
                AbbrevOf = True
                Exit Function
            End If
        Next i
        Exit Function
    End If
    j = 1
    For i = 1 To Len(x)
        j = InStr(j, y, Mid$(x, i, 1))
        If j = 0 Then Exit Function
        j = j + 1
    Next i
    AbbrevOf = True
End Function

Private Function TokensMatch(ByRef ta() As String, ByRef da() As Boolean, ByVal na As Long, ByRef tb() As String, ByRef db() As Boolean, ByVal nb As Long) As Boolean
    Dim i As Long, total As Long
    If na <> nb Or na = 0 Then Exit Function
    For i = 1 To na
        total = total + Len(ta(i))
    Next i
    If total < 2 Then Exit Function
    For i = 1 To na
        If ta(i) <> tb(i) Then
            If i = 1 Then Exit Function
            If Not AbbrevOf(ta(i), da(i), tb(i)) Then
                If Not AbbrevOf(tb(i), db(i), ta(i)) Then Exit Function
            End If
        End If
    Next i
    TokensMatch = True
End Function

' Ek ve kısaltma: şirket türü eki (A.Ş., Ltd. Şti., Inc.), noktalı ya da bilinen kısaltma (San., Tic., Müh., Intl) dışında aynı ad
Private Function ClassifyNames(ByRef it As MisItem, ByRef lRaw() As String, ByRef lNum() As Boolean, ByVal nL As Long) As Boolean
    Dim kt() As String, kd() As Boolean, nK As Long, k2() As String, kd2() As Boolean, nK2 As Long
    Dim ct() As String, cd() As Boolean, nC As Long, c2() As String, cd2() As Boolean, nC2 As Long
    Dim i As Long, h As Long, n1 As Long, n2 As Long, b1 As Long, b2 As Long, best As Long
    If Not mEsReady Then
        Set mEsFirst = NewSet()
        ReDim mEsNext(1 To nL + 1)
        For i = 1 To nL
            If Not lNum(i) Then
                nC = EsTokens(lRaw(i), ct, cd)
                If nC > 0 Then
                    h = IndexGet(mEsFirst, ct(1))
                    If h = 0 Then
                        IndexPut mEsFirst, ct(1), i
                    Else
                        mEsNext(i) = mEsNext(h)
                        mEsNext(h) = i
                    End If
                End If
            End If
        Next i
        mEsReady = True
    End If
    nK = EsTokens(it.KeyRaw, kt, kd)
    If nK = 0 Then Exit Function
    i = IndexGet(mEsFirst, kt(1))
    If i = 0 Then Exit Function
    nK2 = SoftTokens(kt, kd, nK, k2, kd2)
    Do While i > 0
        nC = EsTokens(lRaw(i), ct, cd)
        If TokensMatch(kt, kd, nK, ct, cd, nC) Then
            n1 = n1 + 1
            If b1 = 0 Or i < b1 Then b1 = i
        Else
            nC2 = SoftTokens(ct, cd, nC, c2, cd2)
            If TokensMatch(k2, kd2, nK2, c2, cd2, nC2) Then
                n2 = n2 + 1
                If b2 = 0 Or i < b2 Then b2 = i
            End If
        End If
        i = mEsNext(i)
    Loop
    If n1 > 0 Then best = b1 Else best = b2
    If best = 0 Then Exit Function
    SetMatch it, best, lRaw, lNum
    it.Reason = "Ek veya kısaltma farkı"
    it.Safe = False
    it.FixKey = True
    If (n1 > 1) Or (n1 = 0 And n2 > 1) Then
        it.Detail = "Birden fazla benzer değer var. Önerileni kontrol et."
    ElseIf FirmDiff(it.KeyRaw, it.ListRaw) Then
        it.Detail = "Şirket türü farklı (A.Ş., Ltd. Şti. gibi); başka şirket olabilir. Önerileni kontrol et."
    ElseIf n1 > 0 Then
        it.Detail = "Şirket türü eki ya da kısaltma dışında aynı. Önerileni kontrol et."
    Else
        it.Detail = "Sanayi, Ticaret gibi genel sözcükler dışında aynı. Önerileni kontrol et."
    End If
    ClassifyNames = True
End Function

Private Sub ClassifyOne(ByRef it As MisItem, ByRef lRaw() As String, ByRef lNum() As Boolean, ByRef lFold() As String, ByVal nL As Long, ByVal mClean As Object, ByVal mPlain As Object, ByVal mFold As Object, ByVal mAlnum As Object)
    Dim s As String, idx As Long, f As String, sp As String, i As Long, limit As Long, d As Long, best As Long, bestIdx As Long, ties As Long, fa As String, otherTag As String, cutA As String, cutB As String, pk As String, z As String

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
    If ClassifyExtra(it, lRaw, lNum) Then Exit Sub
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
        it.Safe = DotSame(s, CStr(it.ListRaw)) And IndexGet(mEsFoldDup, f) = 0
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
        If IndexGet(mEsFoldDup, f) > 0 Then
            it.Detail = "Birden fazla benzer değer var. Önerileni kontrol et."
        ElseIf Not it.Safe Then
            it.Detail = "Türkçe harfi farklı; başka değer olabilir."
        End If
        Exit Sub
    End If
    ' Noktalama
    fa = AlnumOnly(f)
    If Len(fa) > 0 Then
        idx = IndexGet(mAlnum, fa)
        If idx > 0 Then
            ' İşaretler atılınca aynı kalan iki kod aynı kod olmayabilir: A-1-23 ile A-12-3, 12.505 ile 125,05 (26 Aralık 2026).
            ' Rakamların ayrıldığı yer çelişiyorsa, karşı taraf sayıysa ya da listede iki aday varsa öneri kendiliğinden uygulanmaz.
            SetMatch it, idx, lRaw, lNum
            it.Reason = "Noktalama farkı"
            it.FixKey = True
            cutA = DigitCuts(f)
            cutB = DigitCuts(lFold(idx))
            ' Aynı gruplar başka ayırıcıyla ya da bir yanda hiç ayırıcısız (218.27.227 ile 21827227)
            pk = ChainOf(f)
            z = ChainOf(lFold(idx))
            sp = ""
            If SignNeg(s) = SignNeg(CStr(it.ListRaw)) And Not (lNum(idx) And (InStr(s, ".") > 0 Or InStr(s, ",") > 0)) Then
                If CodeSame(f, lFold(idx), 1) Then
                    sp = "1"
                ElseIf IndexGet(mEsAlDup, fa) = 0 And DotSame(s, CStr(it.ListRaw)) Then
                    If CodeSame(f, lFold(idx), 3) Then sp = "3"
                End If
            End If
            If sp = "1" Or (Len(pk) > 0 And (pk = z Or fa = lFold(idx))) Or (Len(z) > 0 And fa = f) Then
                it.Safe = (IndexGet(mEsAlDup, fa) = 0) And DotSame(s, CStr(it.ListRaw))
                If IndexGet(mEsAlDup, fa) > 0 Then
                    it.Detail = "Birden fazla benzer değer var. Önerileni kontrol et."
                ElseIf Not it.Safe Then
                    it.Detail = "Türkçe harfi farklı; başka değer olabilir."
                Else
                    it.Detail = "Harfler aynı, nokta veya işaretler farklı."
                End If
            ElseIf SignNeg(s) <> SignNeg(CStr(it.ListRaw)) Then
                it.Safe = False
                it.Detail = "Eksi işareti ya da parantez farklı; eksi bir değer olabilir. Önerileni kontrol et."
            ElseIf IndexGet(mEsAlDup, fa) > 0 Then
                it.Safe = False
                it.Detail = "Birden fazla benzer değer var. Önerileni kontrol et."
            ElseIf Not (CutsIn(cutA, cutB) Or CutsIn(cutB, cutA)) Then
                it.Safe = False
                it.Detail = "Rakamlar aynı ama ayrıldıkları yer farklı; başka bir kod olabilir. Önerileni kontrol et."
            ElseIf lNum(idx) And (InStr(s, ".") > 0 Or InStr(s, ",") > 0) Then
                it.Safe = False
                it.Detail = "Sayının yazımı farklı; ondalık yerini kontrol et."
            ElseIf MarkSig(BareNeg(f, SignNeg(s)), True) <> MarkSig(BareNeg(lFold(idx), SignNeg(s)), True) Then
                it.Safe = False
                it.Detail = "Anlam taşıyan işaret farklı (ondalık, kesir, eksi, + gibi). Önerileni kontrol et."
            ElseIf Not SplitSame(f, lFold(idx)) Then
                it.Safe = False
                it.Detail = "Rakamlar aynı ama ayrıldıkları yer farklı; başka bir kod olabilir. Önerileni kontrol et."
            ElseIf Not DotSame(s, CStr(it.ListRaw)) Then
                it.Safe = False
                it.Detail = "Türkçe harfi farklı; başka değer olabilir."
            Else
                it.Safe = True
                it.Detail = "Harfler aynı, nokta veya işaretler farklı."
            End If
            If sp = "3" And Not it.Safe Then it.Detail = "Kodun harf ve rakamları aynı, ayırıcısı farklı ya da yalnız bir yanda. Önerileni kontrol et."
            Exit Sub
        End If
    End If
    pk = PartKey(s)
    If Len(pk) > 0 Then
        idx = IndexGet(mEsPart, pk)
        If idx > 0 Then
            SetMatch it, idx, lRaw, lNum
            it.Reason = "Baştaki sıfır eksik"
            it.Safe = (IndexGet(mEsPartDup, pk) = 0)
            it.FixKey = (Len(fa) < Len(AlnumOnly(lFold(idx))))
            it.Detail = "Kodun parçalarında baştaki sıfır farklı."
            If Not it.Safe Then
                it.Detail = it.Detail & " Listede buna uyan birden fazla değer var. Önerileni kontrol et."
            ElseIf Not DotSame(s, CStr(it.ListRaw)) Then
                it.Safe = False
                it.Detail = it.Detail & " " & "Türkçe harfi farklı; başka değer olabilir."
            ElseIf (MarkSig(f, False) <> MarkSig(lFold(idx), False) Or InStr(MarkSig(f, False), ".") > 0 Or InStr(MarkSig(f, False), ",") > 0) And Not CodeSame(f, lFold(idx), 2) Then
                it.Safe = False
                If DotCode(f) And DotCode(lFold(idx)) Then
                    it.Detail = it.Detail & " " & "Önerileni kontrol et."
                Else
                    it.Detail = it.Detail & " " & "Anlam taşıyan işaret farklı (ondalık, kesir, eksi, + gibi). Önerileni kontrol et."
                End If
            End If
            Exit Sub
        End If
    End If
    If ClassifyNames(it, lRaw, lNum, nL) Then Exit Sub
    pk = OrderKey(s)
    If Len(pk) > 0 Then
        idx = IndexGet(mEsOrd, pk)
        If idx > 0 Then
            SetMatch it, idx, lRaw, lNum
            it.Reason = "Sözcük sırası farklı"
            it.Safe = False
            it.FixKey = True
            If IndexGet(mEsOrdDup, pk) > 0 Then
                it.Detail = "Birden fazla benzer değer var. Önerileni kontrol et."
            Else
                it.Detail = "Aynı sözcükler, sırası farklı. Önerileni kontrol et."
            End If
            Exit Sub
        End If
    End If
    ' Olası yazım hatası: kısa kodlarda ve rakamı farklı değerlerde önerilmez. Kodda (rakam var, uzun sözcük yok) bir harf farkı
    ' başka koddur: F-11-12 ile E-11-12
    If Len(fa) >= 4 And (Len(DigitsIn(fa)) = 0 Or LongWord(fa)) Then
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
    Dim nSafe As Long, nTypo As Long, nNone As Long, nListSide As Long, msg As String, ex As String, ans As Long, wsR As Object, sumSpace As Long, sumTr As Long, sumNum As Long, sumPunct As Long, nCase As Long, caseNote As String, sumDate As Long, sumZero As Long, nAbbr As Long, nCheck As Long, sumPhone As Long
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
                Case "Tarih farklı yazılmış": sumDate = sumDate + kept(i).Cnt
                Case "Baştaki sıfır eksik": sumZero = sumZero + kept(i).Cnt
                Case "Telefon farklı yazılmış": sumPhone = sumPhone + kept(i).Cnt
                Case Else: sumTr = sumTr + kept(i).Cnt
            End Select
        ElseIf kept(i).Reason = "Olası yazım hatası" Then
            nTypo = nTypo + kept(i).Cnt
        ElseIf kept(i).Reason = "Ek veya kısaltma farkı" Or kept(i).Reason = "Sözcük sırası farklı" Then
            nAbbr = nAbbr + kept(i).Cnt
        ElseIf kept(i).Reason = "Listede yok" Then
            nNone = nNone + kept(i).Cnt
        Else
            nCheck = nCheck + kept(i).Cnt
        End If
    Next i
    msg = rowsBad & " satır listede eşleşmedi:" & vbCrLf
    If sumSpace > 0 Then msg = msg & "- Boşluk veya görünmez karakter: " & sumSpace & vbCrLf
    If sumTr > 0 Then msg = msg & "- Türkçe karakter veya harf farkı: " & sumTr & vbCrLf
    If sumNum > 0 Then msg = msg & "- Metin olarak kayıtlı sayı: " & sumNum & vbCrLf
    If sumPunct > 0 Then msg = msg & "- Noktalama farkı: " & sumPunct & vbCrLf
    If sumDate > 0 Then msg = msg & "- Tarih farklı yazılmış: " & sumDate & vbCrLf
    If sumZero > 0 Then msg = msg & "- Baştaki sıfır eksik: " & sumZero & vbCrLf
    If sumPhone > 0 Then msg = msg & "- Telefon farklı yazılmış: " & sumPhone & vbCrLf
    If nAbbr > 0 Then msg = msg & "- Ek, kısaltma veya sözcük sırası farkı (kontrol et): " & nAbbr & vbCrLf
    If nCheck > 0 Then msg = msg & "- Kendiliğinden düzeltilmeyecek fark (kontrol et): " & nCheck & vbCrLf
    If nTypo > 0 Then msg = msg & "- Olası yazım hatası: " & nTypo & vbCrLf
    If nNone > 0 Then msg = msg & "- Listede gerçekten yok: " & nNone & vbCrLf
    For i = 1 To m
        If Len(FixText(kept(i))) > 0 Then
            ex = vbCrLf & "Örnek: [" & ShowRaw(kept(i).KeyRaw, kept(i).KeyIsDate) & "] ve [" & ShowRaw(kept(i).ListRaw, kept(i).ListIsDate) & "]. " & kept(i).Detail & vbCrLf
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
        Say "Rapor sayfasının başındaki toplu onayda bir türün hepsini birden, listede tek tek Düzelt sütununu Evet veya Hayır yap, gerekirse önerilen değeri değiştir. Sonra menüden Eşleşme düzeltmelerini uygula'yı seç."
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

' Aynı türden onaylar tek onayda toplanır; aday belirsizse ya da fark harf (KIL, KİL), eksi, ondalık
' ya da şirket türüyse ("" döner) toplu onay verilmez. Web'deki eşi: matchGroups, bulkRisk
Private Function GroupOf(ByRef it As MisItem) As String
    Dim d As String, tek As Boolean, yakin As Boolean
    If it.Safe Or it.Reason = "Listede yok" Then Exit Function
    d = it.Detail
    ' Açıklama arayüz dilinde yazılıdır; karşılaştırılan metin de derlemede sözlüğe bağlanır. Koşul satırına taşıma: orada metin
    ' sözlüğe bağlanmaz, İngilizce arayüzde eksi ve ondalık farkı toplu onaya girer (27 Aralık 2026)
    tek = HasNote(d, "Birden fazla benzer değer var. Önerileni kontrol et.") Or HasNote(d, "Listede buna uyan birden fazla değer var. Önerileni kontrol et.")
    tek = tek Or HasNote(d, "Gün ile ay yer değiştirmiş olabilir. Önerileni kontrol et.") Or HasNote(d, "Türkçe harfi farklı; başka değer olabilir.")
    tek = tek Or HasNote(d, "Eksi işareti ya da parantez farklı; eksi bir değer olabilir. Önerileni kontrol et.")
    tek = tek Or HasNote(d, "Sayının yazımı farklı; ondalık yerini kontrol et.")
    tek = tek Or HasNote(d, "Anlam taşıyan işaret farklı (ondalık, kesir, eksi, + gibi). Önerileni kontrol et.")
    tek = tek Or HasNote(d, "Rakamlar aynı ama ayrıldıkları yer farklı; başka bir kod olabilir. Önerileni kontrol et.")
    yakin = HasNote(d, "Kodun harf ve rakamları aynı, ayırıcısı farklı ya da yalnız bir yanda. Önerileni kontrol et.")
    If tek Then Exit Function
    If it.Reason = "Noktalama farkı" And Not yakin And (DecIn(it.KeyRaw) Or DecIn(it.ListRaw)) Then Exit Function
    If LetterRisk(it.KeyRaw, it.ListRaw) Or FirmDiff(it.KeyRaw, it.ListRaw) Or HatOnly(it.KeyRaw, it.ListRaw) Then Exit Function
    GroupOf = it.Reason
    If it.Reason = "Noktalama farkı" Then GroupOf = it.Reason & "|" & it.Detail
End Function

Private Function HasNote(ByVal d As String, ByVal note As String) As Boolean
    HasNote = InStr(d, note) > 0
End Function

' Fark yalnız şapkadaysa (Kar payı, Kâr payı) yazım hatası değil başka sözcük olabilir. Web'deki eşi: hatOnly
Private Function HatOnly(ByVal a As String, ByVal b As String) As Boolean
    a = UpperTr(CleanInvisible(a))
    b = UpperTr(CleanInvisible(b))
    If a <> b Then HatOnly = (NoHat(a) = NoHat(b))
End Function

Private Function NoHat(ByVal s As String) As String
    s = Replace(Replace(s, ChrW$(226), "A"), ChrW$(194), "A")
    s = Replace(Replace(s, ChrW$(238), ChrW$(304)), ChrW$(206), ChrW$(304))
    s = Replace(Replace(s, ChrW$(251), "U"), ChrW$(219), "U")
    NoHat = Replace(s, ChrW$(770), "")
End Function

' İki rakam arasında nokta ya da virgül
Private Function DecIn(ByVal s As String) As Boolean
    Dim i As Long, c As String
    For i = 2 To Len(s) - 1
        c = Mid$(s, i, 1)
        If (c = "." Or c = ",") And IsDg(Mid$(s, i - 1, 1)) And IsDg(Mid$(s, i + 1, 1)) Then DecIn = True
    Next i
End Function

' Sade hâli aynı bir sözcük iki yanda başka harfle mi yazılmış (KIL, KİL). Web'deki eşi: letterRisk
Private Function LetterRisk(ByVal a As String, ByVal b As String) As Boolean
    Dim w1 As Variant, w2 As Variant, i As Long, j As Long, x As String, y As String
    w1 = Split(WordsOf(a), " ")
    w2 = Split(WordsOf(b), " ")
    For i = LBound(w1) To UBound(w1)
        x = w1(i)
        For j = LBound(w2) To UBound(w2)
            y = w2(j)
            If Len(x) > 0 And FoldTr(x) = FoldTr(y) Then
                If DotSame(x, y) = False Then LetterRisk = True
            End If
        Next j
    Next i
End Function

Private Function WordsOf(ByVal s As String) As String
    Dim i As Long, c As String, r As String
    For i = 1 To Len(s)
        c = Mid$(s, i, 1)
        ' LCase ve UCase İ harfini değiştirmeyebilir; önce sadeleştirilir
        If IsDg(c) Or LCase$(FoldTr(c)) <> UCase$(FoldTr(c)) Then r = r & c Else r = r & " "
    Next i
    WordsOf = r
End Function

' Raporun başına tür başına tek satır: Düzelt = Evet olursa o türün bütün satırları düzelir. yer(i): i. satırın türünün satırı; dönen: ilk ayrıntı satırı
Private Function WriteGroups(ByVal ws As Object, ByRef items() As MisItem, ByVal m As Long, ByRef yer() As Long) As Long
    Dim s As Object, i As Long, g As Long, k As Long, t As String, heads As Variant
    Set s = NewSet()
    ReDim yer(1 To m)
    WriteGroups = 6
    For i = 1 To m
        t = GroupOf(items(i))
        If Len(t) > 0 Then
            k = IndexGet(s, t)
            If k = 0 Then
                g = g + 1
                k = g
                IndexPut s, t, g
                ws.Cells(6 + g, 1).Value = items(i).Reason
                ws.Cells(6 + g, 2).NumberFormat = "@"
                ws.Cells(6 + g, 2).Value = ShowRaw(items(i).KeyRaw, items(i).KeyIsDate) & " → " & ShowRaw(items(i).ListRaw, items(i).ListIsDate)
                ws.Cells(6 + g, 3).Value = 0
                ws.Cells(6 + g, 4).Value = 0
                ws.Cells(6 + g, 5).Value = "'" & items(i).Detail
                ws.Cells(6 + g, 6).Value = "Hayır"
            End If
            yer(i) = 6 + k
            If CStr(ws.Cells(6 + k, 5).Value) <> items(i).Detail Then ws.Cells(6 + k, 5).Value = ""
            ws.Cells(6 + k, 3).Value = ws.Cells(6 + k, 3).Value + items(i).Cnt
            ws.Cells(6 + k, 4).Value = ws.Cells(6 + k, 4).Value + 1
        End If
    Next i
    If g = 0 Then Exit Function
    ws.Cells(5, 1).Value = "Toplu onay: Düzelt = Evet yapılan türün bütün satırları düzelir. Tek tek bakmak için aşağıdaki listeyi kullan."
    ws.Cells(5, 1).Font.Bold = True
    heads = Array("Neden", "Örnek", "Satır", "Değer", "Açıklama", "Düzelt")
    For i = 0 To 5
        ws.Cells(6, i + 1).Value = heads(i)
    Next i
    ws.Range("A6:F6").Font.Bold = True
    ws.Range(ws.Cells(7, 6), ws.Cells(6 + g, 6)).Interior.Color = RGB(255, 242, 204)
    WriteGroups = 9 + g
    ' İlk ayrıntı satırı uygulama sırasında buradan okunur (sütun gizli)
    ws.Cells(1, 10).Value = 9 + g
End Function

Private Function WriteReport(ByRef items() As MisItem, ByVal m As Long, ByVal keyRng As Object, ByVal listRng As Object, ByVal safeOnly As Boolean) As Object
    Dim wb As Object, ws As Object, heads As Variant, i As Long, nm As String, b As Long, yer() As Long, a() As Variant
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
    b = 6
    If m > 0 Then b = WriteGroups(ws, items, m, yer)
    For i = 0 To 9
        ws.Cells(b - 1, i + 1).Value = heads(i)
    Next i
    With ws.Range(ws.Cells(b - 1, 1), ws.Cells(b - 1, 10))
        .Font.Bold = True
        .Font.Color = RGB(255, 255, 255)
        .Interior.Color = RGB(22, 32, 44)
    End With
    If m > 0 Then
        ws.Range(ws.Cells(b, 1), ws.Cells(b - 1 + m, 2)).NumberFormat = "@"
        ws.Range(ws.Cells(b, 8), ws.Cells(b - 1 + m, 8)).NumberFormat = "@"
        ws.Range(ws.Cells(b, 4), ws.Cells(b - 1 + m, 5)).NumberFormat = "@"
    End If
    If m > 0 Then
        ReDim a(1 To m, 1 To 11)
        For i = 1 To m
            a(i, 1) = ShowRaw(items(i).KeyRaw, items(i).KeyIsDate)
            a(i, 2) = ShowRaw(items(i).ListRaw, items(i).ListIsDate)
            a(i, 3) = items(i).Cnt
            a(i, 4) = items(i).Reason
            a(i, 5) = items(i).Detail
            a(i, 6) = "Hayır"
            If items(i).Safe Then a(i, 6) = "Evet"
            If items(i).FixKey Then
                a(i, 7) = "Bu tablo"
                a(i, 8) = a(i, 2)
            Else
                a(i, 7) = "Liste"
                a(i, 8) = a(i, 1)
            End If
            If items(i).Reason = "Listede yok" Then a(i, 8) = ""
            ' Tür: değiştirilecek hücrenin eski türü ve yeni değerin türü
            a(i, 10) = TypeLetter(items(i).KeyIsNum, items(i).KeyIsDate) & TypeLetter(items(i).ListIsNum, items(i).ListIsDate)
            If yer(i) > 0 Then a(i, 11) = yer(i)
        Next i
        ws.Range(ws.Cells(b, 1), ws.Cells(b - 1 + m, 11)).Value = a
    End If
    On Error Resume Next
    If m > 0 Then
        ws.Range(ws.Cells(b, 6), ws.Cells(b - 1 + m, 7)).Interior.Color = RGB(255, 242, 204)
        ws.Range(ws.Cells(b, 8), ws.Cells(b - 1 + m, 8)).Interior.Color = RGB(255, 242, 204)
        ReportValidation ws, m, b
    End If
    ws.Columns(10).Hidden = True
    ws.Columns(11).Hidden = True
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

' Tür harfi: n sayı, d gerçek tarih, s metin
Private Function TypeLetter(ByVal isNum As Boolean, ByVal isDate As Boolean) As String
    If isDate Then
        TypeLetter = "d"
    ElseIf isNum Then
        TypeLetter = "n"
    Else
        TypeLetter = "s"
    End If
End Function

' Raporda gg.aa.yyyy görünen gerçek tarihi hücredeki sayıya çevirir; tarih değilse olduğu gibi bırakır
Private Function DateBack(ByVal shown As String, ByRef ok As Boolean) As String
    Dim n As Long, amb As Boolean
    n = DateTextSerial(shown, "dmy", amb)
    ok = (n > 0)
    If ok Then DateBack = CStr(CDbl(n)) Else DateBack = shown
End Function

Private Function FirstDateFormat(ByVal rng As Object) As String
    Dim arr As Variant, r As Long
    FirstDateFormat = OtoDF()   ' İngilizcede ay adıyla: 02.03.2026 ABD'li okura 3 Şubat'tır
    arr = ColumnArray(rng)
    For r = 1 To UBound(arr, 1)
        If VarType(arr(r, 1)) = vbDate Then
            FirstDateFormat = CStr(rng.Cells(r, 1).NumberFormat)
            Exit Function
        End If
    Next r
End Function

Private Sub ReportValidation(ByVal ws As Object, ByVal m As Long, ByVal b As Long)
    ws.Range("L1").Value = "Evet"
    ws.Range("L2").Value = "Hayır"
    ws.Range("M1").Value = "Bu tablo"
    ws.Range("M2").Value = "Liste"
    ws.Columns(12).Hidden = True
    ws.Columns(13).Hidden = True
    ws.Range(ws.Cells(b, 6), ws.Cells(b - 1 + m, 6)).Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$L$1:$L$2"
    ws.Range(ws.Cells(b, 7), ws.Cells(b - 1 + m, 7)).Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$M$1:$M$2"
    If b > 6 Then ws.Range(ws.Cells(7, 6), ws.Cells(b - 3, 6)).Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$L$1:$L$2"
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

Private Sub LoadSide(ByRef sd As SideData, ByVal rng As Object)
    Dim r As Long, h As Long, s As String, isNum As Boolean, nxt() As Long, tail() As Long, v As Variant
    Set sd.Rng = rng
    sd.Arr = ColumnArray(rng)
    sd.Raw = GridOf(rng.Value2)
    Set sd.Idx = NewSet()
    ReDim nxt(1 To UBound(sd.Arr, 1))
    ReDim tail(1 To UBound(sd.Arr, 1))
    For r = 1 To UBound(sd.Arr, 1)
        s = CellPlain(sd.Arr(r, 1), isNum)
        If Len(s) > 0 Then
            s = IIf(isNum, "n:", "s:") & s
            h = IndexGet(sd.Idx, s)
            If h = 0 Then
                IndexPut sd.Idx, s, r
                tail(r) = r
            Else
                nxt(tail(h)) = r
                tail(h) = r
            End If
        End If
    Next r
    sd.Nxt = nxt
    sd.Fmt = ""
    v = rng.NumberFormat
    If VarType(v) = vbString Then sd.Fmt = v
    sd.NoF = False
    v = rng.HasFormula
    If VarType(v) = vbBoolean Then sd.NoF = Not v
End Sub

Private Sub ReplaceIn(ByRef sd As SideData, ByVal sideNo As Long, ByVal oldText As String, ByVal oldIsNum As Boolean, ByVal newText As String, ByVal newIsNum As Boolean, ByRef changed As Long, Optional ByVal dateFmt As String = "")
    Dim r As Long, s As String, isNum As Boolean, isDate As Boolean, cellX As Object, skip As Boolean, fmt As String, newFmt As String, shown As String
    If Len(oldText) = 0 Then Exit Sub
    newFmt = ""
    shown = newText
    If Len(dateFmt) > 0 Then
        ' Gerçek tarihe dönen hücre, karşı taraftaki tarihlerin biçimini alır
        newFmt = dateFmt
        shown = ShowRaw(newText, True)
    ElseIf newIsNum Then
        ' Genel biçim 11 haneden uzun tam sayıyı 8,6907E+12 diye gösterir (13 haneli barkod, gerçek Excel, 26 Aralık 2026)
        newFmt = "General"
        If Abs(CDbl(newText)) >= 100000000000# And CDbl(newText) = Int(CDbl(newText)) Then newFmt = "0"
    ElseIf oldIsNum Then
        newFmt = "@"
    End If
    r = IndexGet(sd.Idx, IIf(oldIsNum, "n:", "s:") & oldText)
    Do While r > 0
        s = CellPlain(sd.Arr(r, 1), isNum, isDate)
        If isNum = oldIsNum And s = oldText Then
            Set cellX = sd.Rng.Cells(r, 1)
            skip = False
            If Not sd.NoF Then skip = cellX.HasFormula
            If Not skip Then
                fmt = sd.Fmt
                If Len(fmt) = 0 Then fmt = CStr(cellX.NumberFormat)
                RememberFix cellX, sd.Raw(r, 1), fmt, IIf(isDate, "d", IIf(VarType(sd.Raw(r, 1)) = vbString, "s", "n")), shown, sideNo, r
                If Len(newFmt) > 0 And newFmt <> fmt Then cellX.NumberFormat = newFmt
                If newIsNum Or Len(dateFmt) > 0 Then
                    PutCell cellX, CDbl(newText), False
                Else
                    PutCell cellX, "'" & newText, False
                End If
                changed = changed + 1
            End If
        End If
        r = sd.Nxt(r)
    Loop
End Sub

Private Sub RememberFix(ByVal cellX As Object, ByVal oldV As Variant, ByVal fmt As String, ByVal kind As String, ByVal shown As String, ByVal sideNo As Long, ByVal r As Long)
    Dim cap As Long
    mStepWrote = True
    mFixN = mFixN + 1
    If mFixN = 1 Then
        ReDim mFixCells(1 To 256)
        ReDim mFixOld(1 To 256)
        ReDim mFixFmt(1 To 256)
        ReDim mFixType(1 To 256)
        ReDim mFixWhy(1 To 256)
        ReDim mFixShown(1 To 256)
        ReDim mFixSide(1 To 256)
        ReDim mFixRow(1 To 256)
    ElseIf mFixN > UBound(mFixCells) Then
        cap = mFixN * 2
        ReDim Preserve mFixCells(1 To cap)
        ReDim Preserve mFixOld(1 To cap)
        ReDim Preserve mFixFmt(1 To cap)
        ReDim Preserve mFixType(1 To cap)
        ReDim Preserve mFixWhy(1 To cap)
        ReDim Preserve mFixShown(1 To cap)
        ReDim Preserve mFixSide(1 To cap)
        ReDim Preserve mFixRow(1 To cap)
    End If
    Set mFixCells(mFixN) = cellX
    ' Eski değer (Value2: tarih ve para birimi yuvarlanmaz), eski tür ve eski biçim ayrı tutulur
    mFixOld(mFixN) = oldV
    mFixFmt(mFixN) = fmt
    mFixType(mFixN) = kind
    mFixWhy(mFixN) = mFixReason
    mFixShown(mFixN) = shown
    mFixSide(mFixN) = sideNo
    mFixRow(mFixN) = r
End Sub

Private Sub ApplyFixes(ByVal ws As Object, ByVal safeOnly As Boolean)
    Dim keyRng As Object, listRng As Object, r As Long, lastR As Long, changed As Long, total As Long, side As String, tp As String, oldT As String, newT As String, keyNum As Boolean, listNum As Boolean, again As Long
    Dim keys As Variant, list As Variant, items() As MisItem, i As Long, rowsLeft As Long, skipped As Long, keyDate As Boolean, listDate As Boolean, okD As Boolean, b As Long, ev As Boolean
    Dim kS As SideData, lS As SideData, kHas As Boolean, lHas As Boolean, calcOld As Long, eNo As Long, eTx As String, keyFmt As String, listFmt As String
    Set keyRng = ReadCellRef(ws, 2)
    Set listRng = ReadCellRef(ws, 3)
    mFixN = 0
    Set mUndoSheet = Nothing
    ' Her hücrede kitabın yeniden hesaplanması 3.000 düzeltmeyi 2-3 dakikaya çıkarıyordu (gerçek Excel, 100.000 satır, 28 Aralık 2026)
    calcOld = CalcOff()
    On Error GoTo Yarim
    b = 6
    If Val(CStr(ws.Cells(1, 10).Value)) > 6 Then b = Val(CStr(ws.Cells(1, 10).Value))
    lastR = b - 1
    Do While Len(CStr(ws.Cells(lastR + 1, 1).Formula)) > 0
        lastR = lastR + 1
    Loop
    For r = b To lastR
        ev = IsYes(ws.Cells(r, 6).Value)
        i = Val(CStr(ws.Cells(r, 11).Value))
        If Not ev And i > 0 Then ev = IsYes(ws.Cells(i, 6).Value)
        If ev And Len(CStr(ws.Cells(r, 9).Value)) = 0 Then
            newT = CStr(ws.Cells(r, 8).Value)
            If Len(newT) > 0 Then
                side = CStr(ws.Cells(r, 7).Value)
                tp = CStr(ws.Cells(r, 10).Value)
                keyDate = (Left$(tp, 1) = "d")
                listDate = (Right$(tp, 1) = "d")
                keyNum = (Left$(tp, 1) = "n") Or keyDate
                listNum = (Right$(tp, 1) = "n") Or listDate
                changed = 0
                mFixReason = CStr(ws.Cells(r, 4).Value)
                ' Gerçek tarih raporda gg.aa.yyyy görünür; hücreyle karşılaştırmak ve yazmak için sayıya çevrilir.
                ' Yeni değer elle tarih olmayan bir şeye çevrildiyse metin olarak yazılır.
                If side = "Liste" Then
                    oldT = CStr(ws.Cells(r, 2).Value)
                    If listDate Then oldT = DateBack(oldT, okD)
                    okD = False
                    If keyDate Then newT = DateBack(newT, okD)
                    If Not lHas Then LoadSide lS, listRng
                    lHas = True
                    If okD And Len(keyFmt) = 0 Then keyFmt = FirstDateFormat(keyRng)
                    ReplaceIn lS, 2, oldT, listNum, newT, keyNum And (okD Or Not keyDate), changed, IIf(okD, keyFmt, "")
                Else
                    oldT = CStr(ws.Cells(r, 1).Value)
                    If keyDate Then oldT = DateBack(oldT, okD)
                    okD = False
                    If listDate Then newT = DateBack(newT, okD)
                    If Not kHas Then LoadSide kS, keyRng
                    kHas = True
                    If okD And Len(listFmt) = 0 Then listFmt = FirstDateFormat(listRng)
                    ReplaceIn kS, 1, oldT, keyNum, newT, listNum And (okD Or Not listDate), changed, IIf(okD, listFmt, "")
                End If
                ws.Cells(r, 9).Value = changed & " hücre düzeltildi"
                total = total + changed
            End If
        End If
    Next r
    If mFixN > 0 Then LogFixes keyRng, listRng
Bitir:
    On Error GoTo 0
    CalcOn calcOld
    If mFixN > 0 Then
        On Error Resume Next
        Application.OnUndo "Eşleşme düzeltmelerini geri al", "'" & ThisWorkbook.Name & "'!Otoformul_GeriAl"
        On Error GoTo 0
    End If
    If eNo <> 0 Then Err.Raise eNo, , eTx
    Application.Calculate
    keys = ColumnArray(keyRng)
    list = ColumnArray(listRng)
    again = DiagnoseKeys(keys, list, items)
    For i = 1 To again
        If Not ExcelFinds(items(i), listRng) Then rowsLeft = rowsLeft + items(i).Cnt
    Next i
    If rowsLeft > 0 Then
        Say total & " hücre düzeltildi. " & rowsLeft & " satır hâlâ eşleşmiyor. Eslesme_Raporu sayfasına bak. Ctrl+Z ile geri alabilirsin." & IIf(total > 0, " Değişen her hücre Eslesme_Degisenler sayfasında; oradan tek tek de geri alınır.", "")
    Else
        Say total & " hücre düzeltildi. Tüm satırlar eşleşti. Ctrl+Z ile geri alabilirsin." & IIf(total > 0, " Değişen her hücre Eslesme_Degisenler sayfasında; oradan tek tek de geri alınır.", "")
    End If
    Exit Sub
Yarim:
    ' Yarıda kalırsa (korumalı sayfa gibi) hesap modu eski hâline döner, yazılan hücreler yine Ctrl+Z ile geri alınır
    eNo = Err.Number
    eTx = Err.Description
    Resume Bitir
End Sub

' ---------- Değişenler listesi: her düzeltmenin eski ve yeni değeri, satır satır geri alma ----------

Private Function ShownOld(ByVal i As Long) As String
    ShownOld = CStr(mFixOld(i))
    If mFixType(i) = "d" Then ShownOld = ShowRaw(ShownOld, True)
End Function

' Geri alma sütununa yazılan eski değer: sayı, Excel'in dilinden bağımsız (ondalık nokta)
Private Function PlainOld(ByVal i As Long) As String
    If VarType(mFixOld(i)) = vbDouble Then PlainOld = Trim$(Str$(mFixOld(i))) Else PlainOld = CStr(mFixOld(i))
End Function

Private Sub LogFixes(ByVal keyRng As Object, ByVal listRng As Object)
    Dim a() As Variant, newK As Variant, newL As Variant, bk(1 To 2) As String, sh(1 To 2) As String, wb As Object, ws As Object, heads As Variant, i As Long, r As Long, stamp As String, nm As String
    Set wb = BookOf(keyRng.Worksheet)
    nm = "Eslesme_Degisenler"
    For i = 1 To wb.Worksheets.Count
        If wb.Worksheets(i).Name = nm Then Set ws = wb.Worksheets(i)
    Next i
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = nm
        heads = Array("Zaman", "Sayfa", "Hücre", "Eski değer", "Yeni değer", "Neden", "Geri al", "Durum", "Eski tür", "Eski biçim", "Kitap", "Yeni formül", "Eski formül")
        For i = 0 To 12
            ws.Cells(1, i + 1).Value = heads(i)
        Next i
        ws.Range("A1:H1").Font.Bold = True
        ws.Range("A1:H1").Font.Color = RGB(255, 255, 255)
        ws.Range("A1:H1").Interior.Color = RGB(22, 32, 44)
        On Error Resume Next
        ws.Columns(1).ColumnWidth = 18
        ws.Columns(2).ColumnWidth = 14
        ws.Columns(3).ColumnWidth = 9
        ws.Columns(4).ColumnWidth = 30
        ws.Columns(5).ColumnWidth = 30
        ws.Columns(6).ColumnWidth = 28
        ws.Columns(7).ColumnWidth = 9
        ws.Columns(8).ColumnWidth = 36
        For i = 9 To 13
            ws.Columns(i).Hidden = True
        Next i
        On Error GoTo 0
    End If
    r = 1
    Do While Len(CStr(ws.Cells(r + 1, 1).Formula)) > 0
        r = r + 1
    Loop
    stamp = Format$(Now, "yyyy-mm-dd hh:nn:ss")
    ws.Range(ws.Cells(r + 1, 1), ws.Cells(r + mFixN, 13)).NumberFormat = "@"
    newK = GridOf(keyRng.Formula)
    newL = GridOf(listRng.Formula)
    sh(1) = keyRng.Worksheet.Name
    sh(2) = listRng.Worksheet.Name
    bk(1) = LogBookName(keyRng)
    bk(2) = LogBookName(listRng)
    ReDim a(1 To mFixN, 1 To 13)
    For i = 1 To mFixN
        a(i, 1) = stamp
        a(i, 2) = sh(mFixSide(i))
        a(i, 3) = mFixCells(i).Address(False, False)
        a(i, 4) = ShownOld(i)
        ' Hücrenin görünen yazısı okunmaz: dar sütunda 13 haneli sayı ######## diye görünür
        a(i, 5) = mFixShown(i)
        a(i, 6) = mFixWhy(i)
        a(i, 7) = "Hayır"
        a(i, 8) = ""
        a(i, 9) = mFixType(i)
        a(i, 10) = mFixFmt(i)
        a(i, 11) = bk(mFixSide(i))
        If mFixSide(i) = 1 Then a(i, 12) = CStr(newK(mFixRow(i), 1)) Else a(i, 12) = CStr(newL(mFixRow(i), 1))
        a(i, 13) = PlainOld(i)
    Next i
    ws.Range(ws.Cells(r + 1, 1), ws.Cells(r + mFixN, 13)).Value = a
    Set mLogWs = ws
    mLogTop = r + 1
    mLogStamp = stamp
    r = r + mFixN
    On Error Resume Next
    ws.Range(ws.Cells(r - mFixN + 1, 7), ws.Cells(r, 7)).Interior.Color = RGB(255, 242, 204)
    On Error GoTo 0
End Sub

' Evet sütunları İngilizce arayüzde Yes yazılarak da işaretlenebilir
Private Function IsYes(ByVal v As Variant) As Boolean
    Dim t As String
    t = LCase$(Trim$(CStr(v)))
    IsYes = (t = "evet" Or t = "yes")
End Function

Private Function BookOf(ByVal sh As Object) As Object
    Set BookOf = sh.Parent
End Function

Private Function LogBookName(ByVal cellX As Object) As String
    LogBookName = cellX.Worksheet.Parent.Name
End Function

Private Function LogCell(ByVal ws As Object, ByVal rowN As Long) As Object
    Set LogCell = Application.Workbooks(CStr(ws.Cells(rowN, 11).Value)).Worksheets(CStr(ws.Cells(rowN, 2).Value)).Range(CStr(ws.Cells(rowN, 3).Value))
End Function

' Geri al sütunu Evet olan satırları eski değerine döndürür; hiçbiri işaretli değilse son düzeltmenin tamamını sorar.
' Hücre düzeltmeden sonra elle değiştirilmişse dokunulmaz.
Public Sub F_EslesmeGeriAl()
    Dim ws As Object, r As Long, lastR As Long, n As Long, skipped As Long, marked As Long, stamp As String, cellX As Object, todo As Boolean, hepsi As Boolean, calcOld As Long
    On Error GoTo Fail
    For r = 1 To Application.ActiveWorkbook.Worksheets.Count
        If Application.ActiveWorkbook.Worksheets(r).Name = "Eslesme_Degisenler" Then Set ws = Application.ActiveWorkbook.Worksheets(r)
    Next r
    If ws Is Nothing Then
        Say "Bu dosyada geri alınacak eşleşme düzeltmesi yok."
        Exit Sub
    End If
    lastR = 1
    Do While Len(CStr(ws.Cells(lastR + 1, 1).Formula)) > 0
        lastR = lastR + 1
    Loop
    For r = 2 To lastR
        If IsYes(ws.Cells(r, 7).Value) And Len(CStr(ws.Cells(r, 8).Value)) = 0 Then marked = marked + 1
    Next r
    If marked = 0 Then
        For r = lastR To 2 Step -1
            If Len(CStr(ws.Cells(r, 8).Value)) = 0 Then
                stamp = CStr(ws.Cells(r, 1).Value)
                Exit For
            End If
        Next r
        If Len(stamp) = 0 Then
            Say "Geri alınacak düzeltme kalmadı."
            Exit Sub
        End If
        ' Evet: yalnız son düzeltme. Hayır: geri alınmamış bütün düzeltmeler. İptal: hiçbiri.
        Select Case AskThree("Geri al sütununda Evet yazan satır yok." & vbCrLf & "Evet: Yalnız son düzeltmeyi (" & stamp & ") geri al." & vbCrLf & "Hayır: Bu dosyadaki bütün eşleşme düzeltmelerini geri al." & vbCrLf & "İptal: Hiçbir şeyi değiştirme." & vbCrLf & vbCrLf & "Tek tek geri almak için İptal de, Eslesme_Degisenler sayfasında Geri al sütununu Evet yap ve bu komutu yeniden çalıştır.")
            Case 1
            Case 2: hepsi = True
            Case Else: Exit Sub
        End Select
    End If
    calcOld = CalcOff()
    For r = 2 To lastR
        todo = False
        If Len(CStr(ws.Cells(r, 8).Value)) = 0 Then
            If marked > 0 Then
                todo = IsYes(ws.Cells(r, 7).Value)
            Else
                todo = hepsi Or (CStr(ws.Cells(r, 1).Value) = stamp)
            End If
        End If
        If todo Then
            Set cellX = LogCell(ws, r)
            ' Hücre hâlâ bizim yazdığımızı mı gösteriyor: formülü ya da görünen yazısı aynıysa evet
            If CStr(cellX.Formula) <> CStr(ws.Cells(r, 12).Value) And CStr(cellX.Text) <> CStr(ws.Cells(r, 5).Value) Then
                ws.Cells(r, 8).Value = "Hücre sonradan değişmiş, dokunulmadı"
                skipped = skipped + 1
            Else
                RestoreCell cellX, CStr(ws.Cells(r, 9).Value), CStr(ws.Cells(r, 13).Value), CStr(ws.Cells(r, 10).Value)
                ws.Cells(r, 8).Value = "Geri alındı"
                n = n + 1
            End If
        End If
    Next r
    CalcOn calcOld
    calcOld = 0
    Application.Calculate
    If skipped > 0 Then
        Say n & " hücre eski değerine döndü. " & skipped & " hücre düzeltmeden sonra değiştiği için dokunulmadı."
    Else
        Say n & " hücre eski değerine döndü."
    End If
    Exit Sub
Fail:
    If calcOld <> 0 Then CalcOn calcOld
    Oops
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
    Dim rng As Object, ar As Object
    On Error GoTo Fail
    If TypeName(Application.Selection) <> "Range" Then Exit Sub
    Set rng = Application.Selection
    SaveUndo rng
    ' Formülün getirdiği "0123" metni metin kalır; Value2: para birimi yuvarlanmaz, tarih kendi biçiminde kalır
    For Each ar In rng.Areas
        ar.Value = KeepText(ar.Value2)
    Next ar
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
