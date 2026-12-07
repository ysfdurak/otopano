Public Sub RunOz(ByVal outPath As String)
    Open outPath For Output As #1
    On Error GoTo Bad
    ActiveWorkbook.Worksheets("Veri").Activate
    ActiveWorkbook.Worksheets("Veri").Range("A2").Select
    ' Tüm grafikler: liste kurulur, hesaplama ve durum çubuğu eski hâline döner (Excel denemesi, 7 Aralık)
    G_Onerilen
    Print #1, "LISTE|" & ActiveSheet.Name & "|" & ActiveSheet.Range("E3").Value & "|" & Application.Calculation
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description
    Close #1
End Sub
