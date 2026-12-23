
' Soruların cevapları: E evet, 1 özeti kur
Private Function OtoQ(ByVal nm As String) As String
    OtoQ = "E~1"
    If nm Like "personel*" Or nm Like "para_sutunu*" Or nm Like "yan_not*" Or nm Like "son_ay*" Or nm Like "siralama*" Or nm Like "olcut*" Or nm Like "stok_saatli*" Or nm Like "satis_fatura*" Or nm Like "pazarsiz*" Or nm Like "hafta_ici*" Or nm Like "yolculuk*" Or nm Like "musteri*" Then OtoQ = "1"
    If nm Like "para_metin*" Then OtoQ = "E~E~1"
End Function
Public Sub RunOz(ByVal outPath As String)
    Dim ws As Object, r As Long, c As Long, s As String
    Open outPath For Output As #1
    On Error GoTo Bad
    ActiveWorkbook.Worksheets(1).Activate
    ActiveWorkbook.Worksheets(1).Range("A3").Select
    QSet OtoQ(ActiveWorkbook.Name)
    X_YoneticiOzeti
    For r = 1 To ActiveWorkbook.Worksheets.Count
        Print #1, "SAYFA|" & ActiveWorkbook.Worksheets(r).Name
        If ActiveWorkbook.Worksheets(r).Range("AN1").Value = "OTOPANO_OZ" Then Set ws = ActiveWorkbook.Worksheets(r)
    Next r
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
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
' İngilizce kullanımda seçim araçları: gün/ay sırası ve ondalık ayraç sütunun bütününden (22 Aralık 2026)
Public Sub RunEn(ByVal outPath As String)
    Dim ws As Object, r As Long, d As Variant, n As Variant, e As Variant
    Open outPath For Output As #1
    On Error GoTo Bad
    OtoSetLang "en"
    Set ws = ActiveWorkbook.Worksheets(1)
    d = Array("11/02/2026", "11/25/2026", "12/03/2026")
    e = Array("02/11/2026", "25/11/2026", "03/12/2026")
    n = Array("1,234", "12,500", "850")
    For r = 0 To 2
        ws.Cells(r + 1, 1).Value = "'" & d(r)
        ws.Cells(r + 1, 2).Value = "'" & e(r)
        ws.Cells(r + 1, 3).Value = "'" & n(r)
    Next r
    ws.Range("A1:B3").Select
    InPlace "todate"
    ws.Range("C1:C3").Select
    InPlace "tonum"
    For r = 1 To 3
        Print #1, "EN|" & CDbl(ws.Cells(r, 1).Value) & "|" & CDbl(ws.Cells(r, 2).Value) & "|" & CDbl(ws.Cells(r, 3).Value)
    Next r
    Print #1, "BICIM|" & ws.Cells(1, 1).NumberFormat
    Print #1, "METIN|" & ApplyValueFn("number", "Total: 1,234 units", "", "") & "|" & ApplyValueFn("number", "Total: 1,234.50", "", "") & "|" & MonthOfValue("March") & "|" & MonthOfValue("Mart") & "|" & TextDec("1.234")
    OtoSetLang "tr"
    Print #1, "TR|" & ApplyValueFn("number", "Tutar 1.250 TL", "", "") & "|" & ApplyValueFn("number", "Tutar 1.250,75", "", "") & "|" & OtoDF()
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
