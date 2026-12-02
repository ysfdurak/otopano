
Public Sub RunOz(ByVal outPath As String)
    Dim ws As Object, r As Long, c As Long, s As String, co As Object
    Open outPath For Output As #1
    On Error GoTo Bad
    ActiveWorkbook.Worksheets(1).Activate
    ActiveWorkbook.Worksheets(1).Range("A2").Select
    QSet "1"
    X_YoneticiOzeti
    Set ws = ActiveSheet
    ws.Calculate
    Print #1, "SAYFA|" & ws.Name
    Print #1, "FORMUL|" & ws.Range("AB5").Formula
    For c = 1 To mPN
        Print #1, "KOL|" & mPNames(c) & "|" & mPKind(c) & "|" & mPUniq(c) & "|" & oSt(c, 1) & "|" & oSt(c, 2)
    Next c
    For r = 1 To 80
        For c = 1 To 90
            s = "" & ws.Cells(r, c).Text
            If Len(s) > 0 Then Print #1, "H|" & r & "," & c & "|" & s
        Next c
    Next r
    On Error Resume Next
    For Each co In ws.ChartObjects
        Print #1, "G|" & co.Chart.ChartTitle.Text & "|" & co.Chart.SeriesCollection(1).HasDataLabels
    Next co
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
