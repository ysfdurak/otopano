
Public Sub RunLam(ByVal outPath As String)
    Dim d As Variant, i As Long, ws As Object, a(1 To 2, 1 To 2) As Variant, b(1 To 3) As Variant, mv As String, s As String
    Open outPath For Output As #1
    On Error GoTo Bad
    Print #1, "CAP|" & FxCap("dyn") & "|" & FxCap("lam") & "|" & FxCap("rgx") & "|" & UseModern("rgx")
    d = LamDefs()
    Print #1, "N|" & (UBound(d) - LBound(d) + 1)
    Set ws = ActiveWorkbook.Worksheets.Add
    ws.Name = "LamDefs"
    For i = LBound(d) To UBound(d)
        ws.Cells(i, 1).Value = "'" & d(i)(0)
        ws.Cells(i, 2).Value = "'" & d(i)(2)
        ws.Cells(i, 3).Value = "'" & d(i)(4)
        ws.Cells(i, 4).Value = "'" & d(i)(5)
        ws.Cells(i, 5).Value = "'" & LamNeed(d(i)(2))
    Next i
    ws.Cells(1, 7).Value = "'" & LamInlineFormula("email")
    ws.Cells(2, 7).Value = "'" & LamInlineFormula("phone")
    ws.Cells(3, 7).Value = "'" & LamInlineFormula("url")
    ws.Cells(4, 7).Value = "'" & LamInlineFormula("number")
    ws.Cells(5, 7).Value = "'" & LamInlineFormula("mask")
    a(1, 1) = "Raf A": a(1, 2) = 200#: a(2, 1) = "Raf B": a(2, 2) = 0.5
    b(1) = "x": b(2) = True: b(3) = ""
    Print #1, "SAME|" & LamSame("yüz beş ", "yüz beş ") & "|" & LamSame(1250.75, "1250.75") & "|" & LamSame(a, "Raf A,200;Raf B,0.5") & "|" & LamSame(a, "Raf A,200;Raf B,0.6") & "|" & LamSame(b, "x,TRUE,") & "|" & LamSame(a, "Raf A,200") & "|" & LamSame(False, "FALSE") & "|" & LamSame("1", "1")
    Print #1, "NEW|" & NewFxIn("=IFS(A1>0,1,TRUE,2)", mv) & "|" & mv
    Print #1, "NEW|" & NewFxIn("=_xlfn._xlws.FILTER(A1:A3,B1:B3>0)+_xlfn.XLOOKUP(1,A:A,B:B)", mv) & "|" & mv
    Print #1, "NEW|" & NewFxIn("=OTO.ABC(A2:A9,B2:B9)", mv) & "|" & mv
    Print #1, "NEW|" & NewFxIn("=SUM(A1:A3)+MYFILTER(1)+DSORT(2)", mv) & "|" & mv
    Print #1, "NEW|" & NewFxIn("=LET(x,REGEXEXTRACT(A1,""\d+""),x)", mv) & "|" & mv
    ' Denetim komutu
    Set ws = ActiveWorkbook.Worksheets("Veri")
    ws.Range("Z1").Formula = "=IFS(1>0,1,TRUE,2)"
    ws.Range("Z2").Formula = "=TEXTJOIN("","",TRUE,""a"",""b"")"
    ws.Range("Z3").Formula = "=SUM(1,2)"
    ws.Range("Z4").Formula = "=MAXIFS(Z1:Z3,Z1:Z3,"">0"")"
    Print #1, "FZ|" & ws.Range("Z1").Formula & "|" & ws.Range("Z2").Formula
    Dim rr As Object
    On Error Resume Next
    Set rr = ws.UsedRange.SpecialCells(-4123)
    Print #1, "SC|" & Err.Number & "|" & (rr Is Nothing)
    If Not rr Is Nothing Then Print #1, "SC|" & rr.Cells.Count & "|" & rr.Address
    Dim cc As Object
    For Each cc In rr.Cells
        Print #1, "CC|" & cc.Address & "|" & cc.Formula
    Next cc
    Err.Clear
    On Error GoTo Bad
    QSet "H"
    X_EskiExcelDenetimi
    Print #1, "WS|" & ActiveWorkbook.Worksheets.Count & "|" & ActiveSheet.Name & "|" & ActiveSheet.UsedRange.Address & "|" & ActiveSheet.Range("A2").Value & "|" & ActiveSheet.Range("B2").Formula
    Set ws = ActiveWorkbook.Worksheets("Eski Excel denetimi")
    For i = 1 To 5
        Print #1, "DEN|" & ws.Cells(i, 1).Value & "|" & ws.Cells(i, 2).Value & "|" & ws.Cells(i, 3).Value & "|" & ws.Cells(i, 4).Value
    Next i
    ' Bu Excel'de LAMBDA yok: açıklama
    X_FormulPaketi
    X_FormulDosyasi
    QSet "H"
    X_ExcelSurumu
    ' Eski yol: e-posta değer olarak
    ActiveWorkbook.Worksheets("Veri").Activate
    ActiveWorkbook.Worksheets("Veri").Range("Y1").Value = "Not"
    ActiveWorkbook.Worksheets("Veri").Range("Y2").Value = "yaz: ali.veli@ornek.com.tr tamam"
    ActiveWorkbook.Worksheets("Veri").Range("Y3").Value = "yok"
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
