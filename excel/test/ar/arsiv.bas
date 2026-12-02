
Public Sub RunOz(ByVal outPath As String)
    Dim ws As Object, r As Long, c As Long, s As String
    Open outPath For Output As #1
    On Error GoTo Bad
    arMemOk = True
    G_ArsDemo
    ArsTraceTail
    Print #1, arTrace;
    Print #1, "IZ"
    Set ws = ActiveSheet
    Print #1, "SAYFA|" & ws.Name
    For r = 1 To 40
        s = ""
        For c = 1 To 8
            s = s & "|" & ws.Cells(r, c).Text
        Next c
        If Len(Replace(s, "|", "")) > 0 Then Print #1, "D|" & r & s
    Next r
    G_ArsRapor
    Set ws = ActiveSheet
    Print #1, "SAYFA|" & ws.Name
    For r = 1 To 14
        s = ""
        For c = 1 To 7
            s = s & "|" & ws.Cells(r, c).Text
        Next c
        If Len(Replace(s, "|", "")) > 0 Then Print #1, "R|" & r & s
    Next r
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
