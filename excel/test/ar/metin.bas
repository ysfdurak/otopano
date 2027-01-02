
' Metin dosyaları: her dosya OpenSource ile açılır, hücreleri yazılır; sonra iki dosya taranıp birleştirilir. Denetleyen: metin_dosya.py
Private Function Kacis(ByVal s As String) As String
    Dim i As Long, k As Long
    For i = 1 To Len(s)
        k = AscW(Mid$(s, i, 1))
        If k < 0 Then k = k + 65536
        Kacis = Kacis & "." & k
    Next i
End Function
Public Sub RunOz(ByVal outPath As String)
    Dim liste As String, f As Integer, n As Long, p(1 To 2000) As String, i As Long, wb As Object, w As Object, ac As Boolean, e As String, r As Long, c As Long, v As Variant, a As Variant, d As Object
    Open outPath For Output As #1
    On Error GoTo Bad
    f = FreeFile
    Open Environ("MDLISTE") For Input As #f
    Do While Not Eof(f)
        n = n + 1
        Line Input #f, p(n)
    Loop
    Close #f
    For i = 1 To n
        If Left$(p(i), 1) = "+" Then
            Set wb = Nothing
            e = ""
            Set wb = OpenSource(Mid$(p(i), 2), ac, e)
            If wb Is Nothing Then
                Print #1, "DOSYA|" & i & "|yok|" & e
            Else
                Set w = wb.Worksheets(1)
                Print #1, "DOSYA|" & i & "|" & wb.Worksheets.Count & "|" & Kacis(w.Name)
                If WorksheetFunction.CountA(w.Cells) > 0 Then
                    a = w.UsedRange.Value
                    For r = 1 To UBound(a, 1)
                        For c = 1 To UBound(a, 2)
                            If Not IsEmpty(a(r, c)) Then If CStr(a(r, c)) <> "" Then Print #1, "H|" & r & "|" & c & "|" & TypeName(a(r, c)) & "|" & Kacis(CStr(a(r, c)))
                        Next c
                    Next r
                End If
                wb.Close False
            End If
        Else
            ' Ayırıcı rastgele içerikte doğrudan
            e = ""
            If Not MetinOku(Mid$(p(i), 2), e) Then Print #1, "HATA|okunamadı"
            a = MetinAyir(e)
            Print #1, "DOSYA|" & i & "|0|"
            If IsArray(a) Then
                For r = 1 To UBound(a, 1)
                    For c = 1 To UBound(a, 2)
                        If Not IsEmpty(a(r, c)) Then Print #1, "H|" & r & "|" & c & "|String|" & Kacis(CStr(a(r, c)))
                    Next c
                Next r
            End If
        End If
    Next i
    Set wb = Workbooks.Add
    ScanFiles Array(Mid$(p(1), 2), Mid$(p(2), 2)), wb
    MergeAll wb
    For Each w In wb.Worksheets
        Print #1, "SAYFA|" & w.Name
        If Left$(w.Name, 5) = "Veri_" Then Set d = w
    Next w
    For r = 1 To 14
        Print #1, "KONTROL|" & SheetByName(wb, SH_CTRL).Cells(r, 1).Value & "|" & SheetByName(wb, SH_CTRL).Cells(r, 2).Value & "|" & SheetByName(wb, SH_CTRL).Cells(r, 3).Value & "|" & SheetByName(wb, SH_CTRL).Cells(r, 4).Value & "|" & SheetByName(wb, SH_CTRL).Cells(r, 5).Value & "|" & SheetByName(wb, SH_CTRL).Cells(r, 6).Value & "|" & SheetByName(wb, SH_CTRL).Cells(r, 8).Value & "|" & SheetByName(wb, SH_CTRL).Cells(r, 9).Value
        If Not SheetByName(wb, SH_REPORT) Is Nothing Then Print #1, "RAPOR|" & SheetByName(wb, SH_REPORT).Cells(r, 1).Value & "|" & SheetByName(wb, SH_REPORT).Cells(r, 2).Value & "|" & SheetByName(wb, SH_REPORT).Cells(r, 4).Value & "|" & SheetByName(wb, SH_REPORT).Cells(r, 6).Value
    Next r
    If d Is Nothing Then Set d = SheetByName(wb, SH_CTRL)
    For r = 1 To 11
        e = ""
        For c = 1 To 7
            e = e & "|" & TypeName(d.Cells(r, c).Value) & ":" & Replace(CStr(d.Cells(r, c).Value), vbLf, "<LF>")
        Next c
        Print #1, "BIRLESIK" & e
    Next r
    v = Array(String$(32767, "a"), "=" & String$(32766, "a"), "012")
    Print #1, "UZUN|" & Len(KeepText(v(0))) & "|" & Len(KeepText(v(1))) & "|" & Left$(KeepText(v(1)), 2) & "|" & KeepText(v(2))
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & i
    Close #1
End Sub
