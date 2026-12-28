
Public Sub RunOz(ByVal outPath As String)
    Dim ws As Object, c As Long, s As String
    Open outPath For Output As #1
    On Error GoTo Bad
    ActiveWorkbook.Worksheets("Veri").Activate
    ActiveWorkbook.Worksheets("Veri").Range("A2").Select
    QSet "1~1~1~1"
    X_YoneticiOzeti
    ' LibreOffice boş diziyi okuyunca durmaz, gerçek Excel 13 verir: ana sayının değerleri hazır olmalı
    If oMain > 0 Then
        If Not OzOk(oMain) Then Print #1, "HATA|ana sayı okunamayan sütun: " & mPNames(oMain)
    End If
    Set ws = ActiveWorkbook.Worksheets("Yönetici özeti")
    ws.Calculate
    Print #1, "ROL|" & ws.Range("B2").Value
    Print #1, "CUMLE|" & ws.Range("B3").Value
    For c = 2 To 14 Step 3
        s = "" & ws.Cells(8, c).Value
        If Len(s) > 0 Then Print #1, "KART|" & s & "|" & ws.Cells(9, c).Value & "|" & ws.Cells(10, c).Value & "|" & ws.Cells(11, c).Value
    Next c
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description
    Close #1
End Sub
