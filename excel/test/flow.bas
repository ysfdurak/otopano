
Public Sub RunFlow(ByVal f1 As String, ByVal f2 As String, ByVal f3 As String, ByVal outPath As String)
    Dim wb As Object, n As Integer, r As Long, ws As Object
    n = FreeFile
    Open outPath For Output As #n
    On Error GoTo Bad
    Print #n, "start"
    Set wb = Application.ActiveWorkbook
    Print #n, "wb " & wb.Name
    ScanFiles Array(f1, f2, f3), wb
    Set ws = SheetByName(wb, SH_CTRL)
    For r = CTRL_FIRST To CTRL_FIRST + 4
        Print #n, ws.Cells(r, 1).Value & "|" & ws.Cells(r, 2).Value & "|" & ws.Cells(r, 3).Value & "|" & ws.Cells(r, 4).Value & "|" & ws.Cells(r, 5).Value & "|" & ws.Cells(r, 6).Value & "|" & ws.Cells(r, 8).Value
    Next r
    Print #n, "scan ok"
    SheetByName(wb, SH_FILTER).Cells(FILTER_FIRST, 2).Value = "Bölge"
    SheetByName(wb, SH_FILTER).Cells(FILTER_FIRST, 3).Value = "eşittir"
    SheetByName(wb, SH_FILTER).Cells(FILTER_FIRST, 4).Value = "Marmara"
    MergeAll wb
    Print #n, "merge ok"
    For Each ws In wb.Worksheets
        Print #n, ws.Name & " " & ws.UsedRange.Rows.Count
    Next ws
    Set ws = SheetByName(wb, SH_REPORT)
    For r = 4 To 12
        Print #n, ws.Cells(r, 1).Value & "|" & ws.Cells(r, 2).Value & "|" & ws.Cells(r, 3).Value & "|" & ws.Cells(r, 4).Value & "|" & ws.Cells(r, 5).Value & "|" & ws.Cells(r, 6).Value
    Next r
    Set ws = SheetByName(wb, "Veri_A")
    Print #n, ws.Cells(1, 1).Value & "|" & ws.Cells(1, 2).Value & "|" & ws.Cells(1, 3).Value & "|" & ws.Cells(1, 4).Value & "|" & ws.Cells(1, 5).Value & "|" & ws.Cells(1, 6).Value & "|" & ws.Cells(1, 7).Value & "|" & ws.Cells(1, 8).Value & "|" & ws.Cells(1, 9).Value
    Print #n, ws.Cells(2, 1).Value & "|" & ws.Cells(2, 2).Value & "|" & ws.Cells(2, 3).Value & "|" & ws.Cells(2, 4).Value & "|" & ws.Cells(2, 5).Value & "|" & ws.Cells(2, 6).Value & "|" & ws.Cells(2, 7).Value & "|" & ws.Cells(2, 8).Value & "|" & ws.Cells(2, 9).Value
    Dim sumC As Double, i As Long
    i = 2
    Do While ws.Cells(i, 5).Value <> ""
        sumC = sumC + ws.Cells(i, 5).Value
        i = i + 1
    Loop
    Print #n, "rows " & (i - 2) & " sum " & Format(sumC, "0.00")
    Close #n
    Exit Sub
Bad:
    Print #n, "ERR " & Err.Number & " " & Err.Description & " trace " & mTrace
    Close #n
End Sub
