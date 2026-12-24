Public Sub RunDusey(ByVal outPath As String)
    Dim ws As Object, wu As Object, c As Long, k As Long
    Open outPath For Output As #1
    On Error GoTo Bad
    Set ws = ActiveWorkbook.Worksheets("Satis")
    For k = 1 To 3
        ws.Activate
        ws.Range("A2").Select
        QSet "Urun!A2~Urun!" & Choose(k, "B2", "C2", "D2") & "~"
        F_Duseyara
        c = 1
        Do While Len(ws.Cells(1, c + 1).Formula) > 0
            c = c + 1
        Loop
        Print #1, "SONUC|" & ws.Cells(1, c).Formula & "|" & ws.Cells(2, c).Text & "|" & ws.Cells(2, c).Formula
    Next k
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA " & Err.Number & " " & Err.Description
    Close #1
End Sub
