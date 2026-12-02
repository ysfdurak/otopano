
Private mQ() As String
Private mQN As Long
Private mQI As Long
Private Sub QSet(ByVal s As String)
    Dim p As Variant, i As Long
    p = Split(s, "~")
    mQN = UBound(p) + 1
    ReDim mQ(1 To mQN + 1)
    For i = 1 To mQN
        mQ(i) = p(i - 1)
    Next i
    mQI = 0
End Sub
Private Function QNext() As String
    mQI = mQI + 1
    If mQI > mQN Then Err.Raise 999, , "kuyruk bitti"
    QNext = mQ(mQI)
End Function
Private Function AskCellUI(ByVal prompt As String) As Object
    Dim s As String, k As Long
    s = QNext()
    k = InStr(s, "!")
    Set AskCellUI = ActiveWorkbook.Worksheets(Left$(s, k - 1)).Range(Mid$(s, k + 1))
End Function
Private Function AskTextUI(ByVal prompt As String, ByVal defaultText As String, ByRef answer As String) As Boolean
    answer = QNext()
    AskTextUI = True
End Function
Private Function AskYesUI(ByVal prompt As String) As Boolean
    Print #1, "ASK: " & Replace(prompt, vbCrLf, " / ")
    AskYesUI = (QNext() = "E")
End Function
Private Function AskThree(ByVal prompt As String) As Long
    Print #1, "ASK3: " & Replace(prompt, vbCrLf, " / ")
    AskThree = CLng(QNext())
End Function
Private Function ExcelFinds(ByRef it As MisItem, ByVal listRng As Object) As Boolean
    ExcelFinds = False
End Function
Private Sub Oops()
    Print #1, "OOPS: " & Err.Number & " " & Err.Description
    Err.Clear
End Sub
Private Function ReadCellRef(ByVal ws As Object, ByVal rowN As Long) As Object
    Set ReadCellRef = ActiveWorkbook.Worksheets(CStr(ws.Cells(rowN, 3).Value)).Range(CStr(ws.Cells(rowN, 4).Value))
End Function
Private Sub DumpItems(ByVal keySheet As String, ByVal listSheet As String)
    Dim keys As Variant, list As Variant, items() As MisItem, n As Long, i As Long
    keys = ColumnArray(ActiveWorkbook.Worksheets(keySheet).Range("A2:A40"))
    list = ColumnArray(ActiveWorkbook.Worksheets(listSheet).Range("A2:A30"))
    n = DiagnoseKeys(keys, list, items)
    For i = 1 To n
        Print #1, "ITEM [" & items(i).KeyRaw & "]x" & items(i).Cnt & " -> [" & items(i).ListRaw & "] | " & items(i).Reason & " | safe=" & items(i).Safe & " | fixKey=" & items(i).FixKey & " | " & items(i).Detail
    Next i
    Print #1, "ITEMS " & n
End Sub
Public Sub RunMis(ByVal outPath As String)
    Dim ws As Object, wl As Object, r As Long
    Open outPath For Output As #1
    On Error GoTo Bad
    Print #1, "ed " & EditDistance("ankra", "ankara", 2) & " " & EditDistance("istnabul", "istanbul", 2) & " " & EditDistance("abc", "xyzq", 1) & " | fold " & FoldTr(" İSTANBUL" & ChrW$(160)) & " | alnum " & AlnumOnly("a.s. ltd")
    DumpItems "Satis", "Liste"
    Set ws = ActiveWorkbook.Worksheets("Satis")
    ws.Activate
    ws.Range("A2").Select
    ' 1: İptal, hiçbir şey değişmemeli
    QSet "Liste!A1~Liste!B1~~3"
    F_Duseyara
    Print #1, "iptal A2 [" & ws.Range("A2").Value & "] rapor=" & SheetExists("Eslesme_Raporu")
    ' 2: Evet, güvenli olanlar düzelir
    ws.Activate
    ws.Range("A2").Select
    QSet "Liste!A1~1"
    F_EslesmeKontrol
    For r = 2 To 18
        Print #1, "KEY" & r & " [" & ws.Cells(r, 1).Formula & "] " & TypeName(ws.Cells(r, 1).Value) & " => " & CStr(ws.Cells(r, 2).Text)
    Next r
    Dim wl2 As Object
    Set wl2 = ActiveWorkbook.Worksheets("Liste")
    For r = 2 To 14
        Print #1, "LST" & r & " [" & wl2.Cells(r, 1).Formula & "] " & TypeName(wl2.Cells(r, 1).Value)
    Next r
    Dim wr As Object
    Set wr = ActiveWorkbook.Worksheets("Eslesme_Raporu")
    For r = 6 To 20
        If Len(wr.Cells(r, 1).Formula) > 0 Then Print #1, "REP " & wr.Cells(r, 1).Value & " | " & wr.Cells(r, 2).Value & " | " & wr.Cells(r, 3).Value & " | " & wr.Cells(r, 4).Value & " | " & wr.Cells(r, 6).Value & " | " & wr.Cells(r, 7).Value & " | " & wr.Cells(r, 8).Value & " | " & wr.Cells(r, 9).Value
    Next r
    ' 3: yazım hatasını onayla
    For r = 6 To 20
        If wr.Cells(r, 4).Value = "Olası yazım hatası" Then wr.Cells(r, 6).Value = "Evet"
    Next r
    wr.Activate
    F_EslesmeUygula
    For r = 2 To 18
        Print #1, "KEY2 " & r & " [" & ws.Cells(r, 1).Formula & "]" & " => " & CStr(ws.Cells(r, 2).Text)
    Next r
    Print #1, "fixes " & mFixN
    ' 4: geri al
    Otoformul_GeriAl
    Print #1, "geri [" & ws.Cells(9, 1).Formula & "] [" & ws.Cells(10, 1).Formula & "]"
    Print #1, "done"
    Close #1
    Exit Sub
Bad:
    Print #1, "ERR " & Err.Number & " " & Err.Description
    Close #1
End Sub
Private Function SheetExists(ByVal nm As String) As Boolean
    Dim w As Object
    For Each w In ActiveWorkbook.Worksheets
        If w.Name = nm Then SheetExists = True
    Next w
End Function
