
' Rastgele sütunlarda eklentinin kararı (TwinCol) ve anahtar sütunu (KeyEnsure); her satırın etiketi, anahtarı ve ölçütü yazılır, excel/test/sumifs_benzet.py denetler
Public Sub RunOz(ByVal outPath As String)
    Dim ws As Object, c As Long, b As Long, i As Long, r As Long, n As Long, nB As Long, v As Variant, s As String, g As Long, ka As Object
    Open outPath For Output As #1
    On Error GoTo Bad
    Set ws = ActiveWorkbook.Worksheets("Ham")
    Do While Len("" & ws.Cells(b * 30 + 1, 1).Value) > 0
        Set mPWs = ws
        mPHdr = b * 30 + 1
        mPFirst = b * 30 + 2
        mPLast = b * 30 + 30
        mPCol1 = 1
        nB = 0
        Do While Len("" & ws.Cells(mPHdr, nB + 1).Value) > 0
            nB = nB + 1
            If nB >= 1000 Then Exit Do
        Loop
        mPN = nB
        ReDim mPExp(1 To nB)
        ReDim mPKeyC(1 To nB)
        ReDim mPKeyN(1 To nB)
        For c = 1 To nB
            v = SourceColumn(c)
            If TwinCol(v, 1, 29) Then
                KeyEnsure c
                Set ka = ActiveWorkbook.Worksheets("Panom_Anahtar")
                g = mPKeyC(c)
                s = ""
                For r = 1 To 29
                    If Not IsError(v(r, 1)) Then
                        If Len(CStr(v(r, 1))) > 0 Then s = s & Chr$(30) & r & Chr$(31) & CStr(v(r, 1)) & Chr$(31) & ka.Cells(r + 1, g).Value
                    ElseIf Len(CStr(ka.Cells(r + 1, g).Value)) > 0 Then
                        s = s & Chr$(30) & r & Chr$(31) & "#HATA" & Chr$(31) & ka.Cells(r + 1, g).Value
                    End If
                Next r
                s = s & Chr$(29)
                For i = 1 To mPKeyN(c)
                    s = s & Chr$(30) & ka.Cells(i + 1, g + 1).Value & Chr$(31) & ka.Cells(i + 1, g + 2).Value
                Next i
                Print #1, "ANAHTAR|" & s
            Else
                Print #1, "DUZ|"
            End If
        Next c
        If Not ka Is Nothing Then ka.Cells.Clear
        b = b + 1
    Loop
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & b & "|" & c
    Close #1
End Sub
