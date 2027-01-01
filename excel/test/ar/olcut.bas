
' Eklentinin ölçüt yazımları (ExpCrit) ve rastgele sütunlar için kararı (TwinCol); sonucu excel/test/sumifs_benzet.py denetler
Public Sub RunOz(ByVal outPath As String)
    Dim ws As Object, r As Long, c As Long, k As Long, i As Long, v As Variant, d() As Variant, tw As Boolean
    Open outPath For Output As #1
    On Error GoTo Bad
    For k = 0 To 3
        For i = 1 To 5
            Print #1, "SABLON|" & k & "|" & ExpCrit("B1", i, k)
        Next i
    Next k
    Print #1, "AYRAC|" & DateSep()
    Set ws = ActiveWorkbook.Worksheets("Ham")
    r = 1
    Do While Len("" & ws.Cells(r, 1).Text) > 0
        ReDim d(1 To 20, 1 To 1)
        For c = 1 To 20
            v = ws.Cells(r, c).Value
            If Not IsEmpty(v) Then d(c, 1) = v
        Next c
        k = 0
        tw = TwinCol(d, 1, 20, k)
        Print #1, "KARAR|" & IIf(tw, 1 + k, 0)
        r = r + 1
    Loop
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description
    Close #1
End Sub
