
' Tam eşitlik çarpanı (TamEq) rastgele sütunlarda: her etiket yalnız kendi hücrelerini tutar, etiketlerin toplamı dolu hücre sayısıdır. Yazar: uslu_kod.py
' Aynı değer hem sayı hem tarih hücresi (45000 ile 15.03.2023): Excel'de ikisi tek değerdir, ayrılmaz; 1.3.6 da böyle
Private Function Cift(ByVal c As Long, ByVal r As Long) As Boolean
    Dim k As Long
    If mTamA(c)(2, r) = 0 Then Exit Function
    For k = 1 To UBound(mTamA(c), 2)
        If k <> r And mTamA(c)(2, k) > 0 And mTamA(c)(4, k) = mTamA(c)(4, r) Then Cift = True
    Next k
End Function

Public Sub RunOz(ByVal outPath As String)
    Dim wv As Object, wt As Object, c As Long, r As Long, k As Long, n As Long, xv As Variant, s As String, m As Object, lb() As String, x As String, t As Double, den As Long
    Open outPath For Output As #1
    On Error GoTo Bad
    Set wv = ActiveWorkbook.Worksheets("Veri")
    wv.Activate
    wv.Range("A2").Select
    If Not ProfileActive() Then Print #1, "PROFIL YOK"
    Set wt = CalcSheet(ActiveWorkbook)
    wt.Range("A1:A99").NumberFormat = "@"
    For c = 2 To mPN
        xv = SourceColumn(c)
        TamScan c
        Set m = NewSet()
        ReDim lb(1 To 99)
        n = 0
        t = 0
        x = SrcRef(c)
        For r = 1 To UBound(xv, 1)
            s = ""
            If Not IsError(xv(r, 1)) Then s = CStr(xv(r, 1))
            If Len(s) > 0 Then
                If IndexGet(m, LCase$(s)) = 0 Then
                    n = n + 1
                    lb(n) = s
                    IndexPut m, LCase$(s), n
                    wt.Cells(n, 1).Value = "'" & s
                    wt.Cells(n, 2).Formula = "=SUMPRODUCT(1*" & TamEq(c, x, "$A$" & n, s) & ")"
                End If
            End If
        Next r
        wt.Calculate
        For k = 1 To n
            r = IndexGet(mTamM(c), LCase$(lb(k)))
            den = den + 1
            If CStr(wt.Cells(k, 2).Value) <> CStr(mTamA(c)(1, r) + mTamA(c)(2, r) + mTamA(c)(3, r)) Then
                If Not Cift(c, r) Then Print #1, "YANLIS|" & mPNames(c) & "|" & lb(k) & "|" & wt.Cells(k, 2).Text & "|" & (mTamA(c)(1, r) + mTamA(c)(2, r) + mTamA(c)(3, r)) & "|" & wt.Cells(k, 2).Formula
            End If
        Next k
    Next c
    xv = TamArgs("SUMIFS('A, B (1)'!$D$2:$D$9,'A, B (1)'!$B$2:$B$9,""=""&$A$4)", 8, r)
    Print #1, "VIRGUL|" & UBound(xv) & "|" & xv(1) & "|" & xv(3)
    Print #1, "UZUN|" & Len(KeepText(String$(32767, "a"))) & "|" & Len(KeepText("=" & String$(32766, "a"))) & "|" & KeepText("012")
    Print #1, "DENENEN|" & den
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & c
    Close #1
End Sub
