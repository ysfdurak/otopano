
' Hata hücresi olan kodlu tablo "düz tablo kurulsun mu? Evet" yolundan geçer: metin kodlar düz sayfada metin kalır, özet kodları ayrı toplar
Public Sub RunOz(ByVal outPath As String)
    Dim ws As Object, wv As Object, d As Object, r As Long
    Open outPath For Output As #1
    On Error GoTo Bad
    K2TestMode True
    Set wv = ActiveWorkbook.Worksheets("Veri")
    wv.Activate
    wv.Range("A2").Select
    QSet "E~1"
    X_YoneticiOzeti
    For r = 1 To ActiveWorkbook.Worksheets.Count
        Print #1, "SAYFA|" & ActiveWorkbook.Worksheets(r).Name
        If ActiveWorkbook.Worksheets(r).Name Like "*(d*z)" Then Set d = ActiveWorkbook.Worksheets(r)
    Next r
    For r = 1 To 30
        Print #1, "DUZ|" & r & "|" & TypeName(d.Cells(r, 2).Value) & "|" & d.Cells(r, 2).Value & "|" & d.Cells(r, 2).NumberFormat
    Next r
    Set ws = ActiveWorkbook.Worksheets("Yönetici özeti")
    Print #1, "NOT|" & ws.Range("B2").Value
    For r = 58 To 97
        If Len("" & ws.Cells(r, 2).Value) > 0 Then Print #1, "SATIR|" & ws.Cells(r, 2).Value & "|" & ws.Cells(r, 3).Value & "|" & ws.Cells(r, 4).Value & "|" & ws.Cells(r, 5).Value
    Next r
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
