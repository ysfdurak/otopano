Private Function ReadCellRef(ByVal ws As Object, ByVal rowN As Long) As Object
    Set ReadCellRef = ActiveWorkbook.Worksheets(CStr(ws.Cells(rowN, 3).Value)).Range(CStr(ws.Cells(rowN, 4).Value))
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
