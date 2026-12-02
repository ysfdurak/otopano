
Public Sub RunOz(ByVal outPath As String)
    Dim ws As Object, ws2 As Object, r As Long, c As Long, s As String
    Open outPath For Output As #1
    On Error GoTo Bad
    ActiveWorkbook.Worksheets("Veri").Activate
    ActiveWorkbook.Worksheets("Veri").Range("A2").Select
    QSet "1"
    X_YoneticiOzeti
    Set ws = ActiveWorkbook.Worksheets("Yönetici özeti")
    ws.Calculate
    For c = 2 To 14 Step 3
        s = "" & ws.Cells(8, c).Value
        If Len(s) > 0 Then Print #1, "KART|" & s & "|" & ws.Cells(10, c).Value & "|" & ws.Cells(11, c).Value & "|HESAP " & ws.Cells(12, c).Value
    Next c
    Print #1, "F13|" & ws.Range("F13").Value
    Print #1, "META|" & ws.Range("AN1").Value & "|" & ws.Range("AO1").Value & "|" & ws.Range("AO2").Value & "|" & ws.Range("AP2").Value & "|" & ws.Range("AO3").Value & "|" & ws.Range("AP3").Value & "|" & ws.Range("AO4").Value & "|" & ws.Range("AP4").Value & "|" & ws.Range("AO5").Value & "|" & ws.Range("AP5").Value
    Print #1, "B19|" & ws.Range("B19").Value
    On Error Resume Next
    Print #1, "SAYFA|" & ws.PageSetup.PrintArea & "|" & ws.PageSetup.FitToPagesWide & "|" & ws.PageSetup.FitToPagesTall & "|" & ws.PageSetup.Orientation
    Err.Clear
    On Error GoTo Bad
    If Len("" & ws.Range("B7").Value) > 0 Then
        Print #1, "ELLE|" & ws.Range("B7").Value & "|" & ws.Range("D7").Value
        ws.Range("C7").Value = Int(ws.Range("AB5").Value * 1.25)
        ws.Calculate
        Print #1, "ELLE_CUMLE|" & ws.Range("B3").Value
        For c = 2 To 14 Step 3
            s = "" & ws.Cells(8, c).Value
            If Len(s) > 0 Then Print #1, "ELLE_KART|" & s & "|" & ws.Cells(10, c).Value & "|" & ws.Cells(11, c).Value
        Next c
    End If
    ws.Activate
    X_OzetSatirlar
    Print #1, "SUZGEC|" & ActiveSheet.Name & "|" & ActiveSheet.AutoFilterMode
    On Error Resume Next
    Print #1, "GORUNUR|" & ActiveSheet.UsedRange.Columns(1).SpecialCells(12).Count & "|" & Err.Number & " " & Err.Description
    Err.Clear
    On Error GoTo Bad
    On Error Resume Next
    OzPdfTo ws, Environ("SCR") & "/oz2.pdf", False
    Print #1, "PDF|" & Err.Number & "|" & Err.Description
    Err.Clear
    ' Önceki rapor: kaydı geçmiş bir güne al, özeti yeniden kur
    OzRegSet OzSigKey() & "_s", "2026-11-03|Eki 2026|Eski etiket|12,0 Mn|eski.xlsx|" & oProf & "| 12000000"
    Print #1, "KAYIT|" & Err.Number & "|" & OzRegGet(OzSigKey() & "_s")
    Err.Clear
    On Error GoTo Bad
    ActiveWorkbook.Worksheets("Veri").Activate
    ActiveWorkbook.Worksheets("Veri").Range("A2").Select
    QSet "1"
    X_YoneticiOzeti
    Set ws2 = ActiveSheet
    Print #1, "B19_2|" & ws2.Name & "|" & ws2.Range("B19").Value
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
