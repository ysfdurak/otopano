
Public Sub RunOz(ByVal outPath As String)
    Dim ws As Object, r As Long, c As Long, s As String
    Open outPath For Output As #1
    On Error GoTo Bad
    ActiveWorkbook.Worksheets("Veri").Activate
    ActiveWorkbook.Worksheets("Veri").Range("A2").Select
    QSet "1"
    X_YoneticiOzeti
    Set ws = ActiveWorkbook.Worksheets("Yönetici özeti")
    ws.Calculate
    Print #1, "ROL|" & ws.Range("B2").Value
    Print #1, "CUMLE|" & ws.Range("B3").Value
    For c = 2 To 14 Step 3
        s = "" & ws.Cells(8, c).Value
        If Len(s) > 0 Then Print #1, "KART|" & s & "|" & ws.Cells(9, c).Value & "|" & ws.Cells(10, c).Value & "|" & ws.Cells(11, c).Value
    Next c
    For r = 5 To 14
        s = "" & ws.Cells(r, 27).Value
        If Len(s) > 0 Then Print #1, "HESAP|" & s & "|" & ws.Cells(r, 28).Value
    Next r
    For r = 14 To 18
        s = "" & ws.Cells(r, 3).Value
        If Len(s) > 0 Then Print #1, "UYARI|" & s
    Next r
    For r = 56 To 61
        s = ""
        For c = 2 To 18
            s = s & ws.Cells(r, c).Value & ";"
        Next c
        Print #1, "TAB|" & r & "|" & s
    Next r
    For r = 71 To 74
        s = ""
        For c = 2 To 9
            s = s & ws.Cells(r, c).Value & ";"
        Next c
        Print #1, "KAL|" & r & "|" & s
    Next r
    Print #1, "GRAFIK|" & ws.ChartObjects.Count
    Print #1, "SUZ0|" & ws.Range("K5").Value & "|" & ws.Range("L5").Value & "|" & ws.Range("AB5").Value & "|" & ws.Range("AD7").Value & "|" & ws.Range("B4").Value
    If Len("" & ws.Range("AD7").Value) > 0 Then
        ws.Range("L5").Value = ws.Range("AD7").Value
        ws.Calculate
        Print #1, "SUZ1|" & ws.Range("L5").Value & "|" & ws.Range("AB5").Value & "|" & ws.Range("AB6").Value & "|" & ws.Range("B3").Value
        For r = 58 To 60
            Print #1, "SUZT|" & ws.Cells(r, 2).Value & "|" & ws.Cells(r, 3).Value & "|" & ws.Cells(r, 4).Value & "|" & ws.Cells(r, 17).Value & "|" & ws.Cells(r, 18).Value & "|" & ws.Cells(r, 6).Value & "|" & ws.Cells(r, 7).Value
        Next r
    End If
    If ws.Range("B4").Interior.Color = RGB(255, 247, 214) Then
        Print #1, "B4KILIT|" & ws.Range("B4").Locked & "|" & ws.Range("C4").MergeCells
        Print #1, "AYKIRI|" & ws.Range("B4").Value & "|" & ws.Range("C4").Value & "|" & ws.Range("AB8").Value & "|" & ws.Range("AB9").Value
        ws.Unprotect
        ws.Range("B4").Value = ws.Range("AQ11").Value
        ws.Calculate
        Print #1, "AYKIRI_DAHIL|" & ws.Range("B4").Value & "|" & ws.Range("AB8").Value & "|" & ws.Range("AB9").Value & "|" & ws.Range("B3").Value
    End If
    ' Korumalı özet sayfasının üstünde Otomatik tasarla: anlaşılır soru, veri sayfasına geçip yeniden kurar
    Set ws = ActiveWorkbook.Worksheets("Yönetici özeti")
    ws.Protect
    ws.Activate
    Print #1, "OOPS_METIN|" & Replace(OopsText(1004, "Unable to set the Value property of the Range class"), vbCrLf, " / ")
    QSet "E~1"
    X_YoneticiOzeti
    Print #1, "KORUMA|" & ActiveSheet.Name & "|" & ActiveWorkbook.Worksheets("Yönetici özeti").Range("B3").Value
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
