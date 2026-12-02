Public Sub RunOz(ByVal outPath As String)
    Dim ids As Variant, i As Long, rl As Variant, m As Long, d As Long, pl As Variant
    Open outPath For Output As #1
    On Error GoTo Bad
    ActiveWorkbook.Worksheets("Veri").Activate
    ActiveWorkbook.Worksheets("Veri").Range("A2").Select
    If Not ProfileActive() Then Print #1, "PROFIL YOK"
    ids = Array("genel", "yonetim", "satis", "finans", "operasyon", "ik", "stok", "bolge", "pazarlama", "musteri", "uretim", "proje", "satinalma")
    For i = 0 To UBound(ids)
        pl = Split(SablonPlan(CStr(ids(i))), ";")
        rl = Split(RpRoleOf(CStr(ids(i))), "|")
        m = RpPickM(Mid$(pl(0), 7), CStr(rl(0)))
        d = RpPickD(Mid$(pl(1), 6), CStr(rl(1)), 0)
        Print #1, "D|" & ids(i) & "|" & (m - 1) & "|" & (d - 1) & "|" & (RpGoal(m) - 1)
    Next i
    For i = 1 To mPN
        If mPKind(i) = K_NUM Then Print #1, "ST|" & i - 1 & "|" & mPNames(i) & "|" & oSt(i, 4) & "|" & oSt(i, 6) & "|" & oSt(i, 9) & "|" & OzMeanLike(i)
    Next i
    Print #1, "AGE|" & (RpAge() - 1) & "|" & (RpStatus(0) - 1)
    Dim sp As GSpec, q As Variant, msg As String
    For Each q In Array("Tutar by Şehir", "monthly Tutar by Kategori", "Tutar by year", "share of Tutar by Kanal", "average Adet by Şehir", "top 5 Kategori by Tutar", "Tutar vs Hedef", "Şehir bazında Tutar", "yıllara göre Tutar")
        If Len(Dir$("/nonexistent")) >= 0 Then
            Dim emp As GSpec
            sp = emp
            msg = ParseChartText(CStr(q), sp)
            Print #1, "ASK|" & q & "|" & sp.Kind & "|" & sp.X & "|" & sp.Y & "|" & sp.Agg & "|" & sp.Grain & "|" & sp.Top & "|" & msg
        End If
    Next q
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description
    Close #1
End Sub
