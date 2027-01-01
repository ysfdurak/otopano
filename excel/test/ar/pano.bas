
' Pano yardımcı tabloları karışan kodlu sütunla; formüller runoz.py OZKAYIT dosyasından excel/test/sumifs_benzet.py ile denetlenir
Public Sub RunOz(ByVal outPath As String)
    Dim mOnce As Variant, wsH As Object, sp As GSpec, ids As Variant, p As Variant, i As Long
    Open outPath For Output As #1
    On Error GoTo Bad
    K2TestMode True
    ActiveWorkbook.Worksheets("Veri").Activate
    ActiveSheet.Range("A2").Select
    If Not ProfileActive() Then Print #1, "PROFIL YOK"
    Set wsH = CalcSheet(ActiveWorkbook)
    ids = Array("lollipop;Raf;;Tutar;;sum", "pareto;Raf;;Tutar;;sum", "slope;Raf;Ay;Tutar;;sum", "sunburst;Raf;Kategori;Tutar;;sum", "bubble;Raf;;Tutar;Tutar;sum", "tBar;Raf;;;;count")
    For i = 0 To UBound(ids)
        p = Split(ids(i), ";")
        ResetSpec sp
        sp.Kind = "k2"
        sp.K = p(0)
        sp.X = p(1)
        sp.X2 = p(2)
        sp.Y = p(3)
        sp.Y2 = p(4)
        sp.Agg = p(5)
        K2Helper wsH, sp
        Print #1, "PANO|" & sp.K & "|" & mKN
    Next i
    ' Kaynakta kod değişince anahtar da değişir; veri altına eklenen satırın anahtarı da hazırdır
    With ActiveWorkbook.Worksheets("Panom_Anahtar")
        i = mPLast
        mOnce = ActiveWorkbook.Worksheets("Veri").Cells(i, 2).Value
        ActiveWorkbook.Worksheets("Veri").Cells(i, 2).Value = "'YENI1"
        ActiveWorkbook.Worksheets("Veri").Cells(i + 1, 2).Value = "'YENI2"
        .Calculate
        Print #1, "CANLI|" & .Cells(i, 1).Value & "|" & .Cells(i + 1, 1).Value
    End With
    ActiveWorkbook.Worksheets("Veri").Cells(i, 2).Value = mOnce
    ActiveWorkbook.Worksheets("Veri").Cells(i + 1, 2).ClearContents
    ActiveWorkbook.Worksheets("Panom_Anahtar").Calculate
    wsH.Calculate
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description
    Close #1
End Sub
