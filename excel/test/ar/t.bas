
Private mQA() As String
Private mQAN As Long
Private mQAI As Long
Private Sub QSet(ByVal s As String)
    Dim p As Variant, i As Long
    p = Split(s, "~")
    mQAN = UBound(p) + 1
    ReDim mQA(1 To mQAN + 1)
    For i = 1 To mQAN
        mQA(i) = p(i - 1)
    Next i
    mQAI = 0
End Sub
Private Function QNext() As String
    mQAI = mQAI + 1
    If mQAI > mQAN Then Err.Raise 999, , "kuyruk bitti"
    QNext = mQA(mQAI)
End Function
Private Function AskCellUI(ByVal prompt As String) As Object
    Dim s As String, k As Long
    s = QNext()
    k = InStr(s, "!")
    Set AskCellUI = ActiveWorkbook.Worksheets(Left$(s, k - 1)).Range(Mid$(s, k + 1))
End Function
Private Function AskTextUI(ByVal prompt As String, ByVal defaultText As String, ByRef answer As String) As Boolean
    Print #1, "PROMPT " & Replace(Replace(Left$(prompt, 700), vbCrLf, " / "), vbLf, " / ")
    answer = QNext()
    AskTextUI = True
End Function
Private Function AskYesUI(ByVal prompt As String) As Boolean
    AskYesUI = (QNext() = "E")
End Function
Private Function AskThree(ByVal prompt As String) As Long
    AskThree = CLng(QNext())
End Function
Private Function ExcelFinds(ByRef it As MisItem, ByVal listRng As Object) As Boolean
    ExcelFinds = False
End Function
Private Sub Oops()
    Print #1, "OOPS: " & Err.Number & " " & Err.Description
    Err.Clear
End Sub
Private Function ScenarioFolder() As String
    ScenarioFolder = ""
End Function
Private Sub RunCommand(ByVal cmd As String)
    Print #1, "CMD " & cmd
End Sub
Private Sub P(ByVal a As String, ByVal b As Variant)
    Print #1, "V|" & a & "|" & CStr(b)
End Sub
Private Sub Sentence(ByVal txt As String)
    Dim sp As GSpec, m As String
    m = ParseChartText(txt, sp)
    Print #1, "S|" & txt & "|" & sp.Kind & "|" & sp.X & "|" & sp.X2 & "|" & sp.Y & "|" & sp.Agg & "|" & sp.Grain & "|" & sp.Top & "|" & sp.WhereCol & "|" & sp.WhereVals & "|" & sp.Years & "|" & IIf(sp.AsColumn, "col", "") & "|" & m & "|" & sp.Note
    If sp.Kind = "single" Then Print #1, "SINGLE|" & txt & "|" & SingleValue(sp)
End Sub
Private Sub Go(ByVal sh As String, ByVal addr As String, ByVal q As String, ByVal cmd As String)
    Dim ws As Object
    Set ws = ActiveWorkbook.Worksheets(sh)
    ws.Activate
    ws.Range(addr).Select
    QSet q
    Print #1, "RUN " & cmd
    Select Case cmd
        Case "F_Eposta": F_Eposta
        Case "F_Telefon": F_Telefon
        Case "F_Link": F_Link
        Case "F_SayiAyikla": F_SayiAyikla
        Case "F_Arasi": F_Arasi
        Case "F_Maske": F_Maske
        Case "F_TurkceOnar": F_TurkceOnar
        Case "F_SifirTamamla": F_SifirTamamla
        Case "F_SayiYazi": F_SayiYazi
        Case "F_BuyukTr": F_BuyukTr
        Case "F_DuzgunTr": F_DuzgunTr
        Case "F_TarihOnar": F_TarihOnar
        Case "F_YerineKoy": F_YerineKoy
        Case "F_Aralik": F_Aralik
        Case "F_Ceyrek": F_Ceyrek
        Case "F_Hafta": F_Hafta
        Case "F_AyEkle": F_AyEkle
        Case "F_AySonu": F_AySonu
        Case "F_IsGunu": F_IsGunu
        Case "F_EsitMi": F_EsitMi
        Case "F_Caprazara": F_Caprazara
        Case "F_YinelenenSay": F_YinelenenSay
        Case "F_ArtiYuzde": F_ArtiYuzde
        Case "F_Medyan": F_Medyan
        Case "F_StdSapma": F_StdSapma
        Case "F_AltToplam": F_AltToplam
        Case "F_Mod": F_Mod
        Case "X_BenzersizListe": X_BenzersizListe
        Case "X_ListeKarsilastir": X_ListeKarsilastir
        Case "X_SayfalaraBol": X_SayfalaraBol
        Case "X_PivotAc": X_PivotAc
        Case "X_VeriProfili": X_VeriProfili
        Case "X_TutarsizSec": X_TutarsizSec
        Case "X_DenetimRaporu": X_DenetimRaporu
        Case "X_AsagiDoldur": X_AsagiDoldur
        Case "X_BosSatirSil": X_BosSatirSil
        Case "X_KirpYerinde": X_KirpYerinde
        Case "X_SayiyaYerinde": X_SayiyaYerinde
        Case "X_TariheYerinde": X_TariheYerinde
        Case "X_TarihAraligi": X_TarihAraligi
        Case "G_Iliski": G_Iliski
        Case "G_Analiz": G_Analiz
        Case "F_Bul": F_Bul
        Case "F_Oncesi": F_Oncesi
        Case "F_Sonrasi": F_Sonrasi
        Case "F_IlkKelime": F_IlkKelime
        Case "F_SonKelime": F_SonKelime
        Case "F_KelimeSay": F_KelimeSay
        Case "F_BosMu": F_BosMu
        Case "F_SayiMi": F_SayiMi
        Case "F_Arada": F_Arada
        Case "F_Esle": F_Esle
        Case "F_IkiSutun": F_IkiSutun
        Case "F_SatirHesap": F_SatirHesap
        Case "F_Karekok": F_Karekok
        Case "F_Kuvvet": F_Kuvvet
        Case "F_Tavan": F_Tavan
        Case "F_Taban": F_Taban
        Case "F_AyAdi": F_AyAdi
        Case "F_GunAdi": F_GunAdi
        Case "F_YilAy": F_YilAy
        Case "F_IsGunuEkle": F_IsGunuEkle
        Case "F_TarihYap": F_TarihYap
        Case "F_Yas": F_Yas
        Case "F_Kur": F_Kur
        Case "F_KdvDahil": F_KdvDahil
        Case "F_KdvHaric": F_KdvHaric
        Case "F_Taksit": F_Taksit
        Case "F_EnCok": F_EnCok
        Case "F_Varyans": F_Varyans
        Case "F_Ceyrek1": F_Ceyrek1
        Case "F_Ceyrek3": F_Ceyrek3
        Case "G_YazProfil": ProfileActive
        Case "G_Yardimci": ProfileActive: EnsureHelpers
    End Select
End Sub
Public Sub RunAll(ByVal outPath As String)
    Dim i As Long, c As Long
    Open outPath For Output As #1
    On Error GoTo Bad
    P "email1", ExtractEmail("Ali <ali.veli+1@firma.com.tr>, tel")
    P "email2", ExtractEmail("yok @ burada")
    P "url", ExtractUrl("bak https://a.com/x?y=1, sonra")
    P "www", ExtractUrl("site www.b.org.")
    P "tel1", ExtractPhone("Tel: 0532 123 45 67 ara")
    P "tel2", ExtractPhone("+90 (532) 123-45-67")
    P "tel3", ExtractPhone("no 12")
    P "num1", ExtractNumber("Fiyat 1.234,50 TL")
    P "num2", ExtractNumber("-12 derece")
    P "between", BetweenMarks("Kod (A12) son", "(", ")")
    P "mask1", MaskText("ali@firma.com")
    P "mask2", MaskText("12345678901")
    P "mask3", MaskText("ab")
    P "moji", FixMojibake("KadÄ±kÃ¶y Ä°ÅŸ Ã§Ä±kÄ±ÅŸÄ± ÄŸ Ãœ")
    P "pad", PadZero(42, 5)
    P "w1", NumberToWordsTr(1234)
    P "w2", NumberToWordsTr(1000)
    P "w3", NumberToWordsTr(2005.5)
    P "w4", NumberToWordsTr(100)
    P "w5", NumberToWordsTr(1000000)
    P "w6", NumberToWordsTr(0)
    P "w7", NumberToWordsTr(-115)
    P "up", UpperTrText("izmir ılık")
    P "lo", LowerTrText("IŞIK İZMİR")
    P "pr", ProperTrText("iZMİR ılıca-ankara")
    P "band", BandsFormula("A2", "90:A;70:B;0:C")
    P "bandbad", BandsFormula("A2", "abc")
    P "bin1", NiceBinStep(1000, 12)
    P "bin2", NiceBinStep(37, 12)
    P "bin3", NiceBinStep(0.9, 12)
    P "sheet", CleanSheetName("A/B:C*")
    Dim nm(1 To 4) As String, vv(1 To 4) As Double, pp(1 To 5) As String
    nm(1) = "Ege": nm(2) = "Marmara": nm(3) = "Akdeniz": nm(4) = "Ic"
    vv(1) = 100: vv(2) = 500: vv(3) = 300: vv(4) = 100
    P "sum", SummarizeTop(nm, vv, 4, "Baslik")
    vv(1) = 0.1: vv(2) = 0.5: vv(3) = 0.3: vv(4) = 0.1
    P "sumpct", SummarizeTop(nm, vv, 4, "Pay")
    pp(1) = "a": pp(2) = "a": pp(3) = "b": pp(4) = "a": pp(5) = "a"
    P "outlier", OutlierIndex(pp, 5)
    P "tok1", TokHit("bolgelere", "bolge")
    P "tok2", TokHit("yillara", "yil")
    P "tok3", TokHit("kalem", "kale")
    ' cumleler
    ActiveWorkbook.Worksheets("Satis").Activate
    ActiveWorkbook.Worksheets("Satis").Range("B5").Select
    QSet "x"
    If ProfileActive() Then
        For c = 1 To mPN
            Print #1, "COL|" & mPNames(c) & "|" & mPKind(c) & "|" & mPSum(c) & "|" & mPUniq(c)
        Next c
        Dim fi As Integer, ln As String
        fi = FreeFile
        Open Environ("SENT") For Input As #fi
        Do While Not EOF(fi)
            Line Input #fi, ln
            If Len(ln) > 0 Then Sentence ln
        Loop
        Close #fi
    End If
    Go "Satis", "A2", "", "G_Yardimci"
    ' metin araclari
    Go "Metin", "A2", "", "F_Eposta"
    Go "Metin", "A2", "", "F_Telefon"
    Go "Metin", "A2", "", "F_Link"
    Go "Metin", "A2", "", "F_SayiAyikla"
    Go "Metin", "A2", "(~)", "F_Arasi"
    Go "Metin", "B2", "", "F_Maske"
    Go "Metin", "C2", "", "F_TurkceOnar"
    Go "Metin", "D2", "5", "F_SifirTamamla"
    Go "Metin", "D2", "TL", "F_SayiYazi"
    Go "Metin", "B2", "", "F_BuyukTr"
    Go "Metin", "B2", "", "F_DuzgunTr"
    Go "Metin", "E2", "", "F_TarihOnar"
    Go "Metin", "B2", "a~X", "F_YerineKoy"
    Go "Metin", "D2", "90:A;50:B;0:C", "F_Aralik"
    Go "Metin", "D2", "2", "F_Mod"
    Go "Metin", "D2", "20", "F_ArtiYuzde"
    Go "Satis", "A2", "", "F_Ceyrek"
    Go "Satis", "A2", "", "F_Hafta"
    Go "Satis", "A2", "2", "F_AyEkle"
    Go "Satis", "A2", "", "F_AySonu"
    Go "Satis", "C2", "", "F_YinelenenSay"
    Go "Satis", "D2", "Satis!E2", "F_EsitMi"
    Go "Satis", "E2", "Urun!A2~Urun!B2~yok", "F_Caprazara"
    Go "Satis", "F2", "", "F_Medyan"
    Go "Satis", "G2", "", "F_StdSapma"
    Go "Liste", "A2", "1~2,3", "G_Iliski"
    Go "Liste", "A2", "", "X_BenzersizListe"
    Go "Liste", "A2", "Urun!A2", "X_ListeKarsilastir"
    Go "Liste", "A2", "E", "X_SayfalaraBol"
    Go "Genis", "A2", "1", "X_PivotAc"
    Go "Liste", "A2", "", "X_VeriProfili"
    Go "Doldur", "A2", "", "X_AsagiDoldur"
    Go "Bos", "A1", "E", "X_BosSatirSil"
    Go "Tutarsiz", "B2", "", "X_TutarsizSec"
    Print #1, "SEL " & Application.Selection.Address
    Go "Tutarsiz", "B2", "", "X_DenetimRaporu"
    Go "Yerinde", "A1:A3", "", "X_KirpYerinde"
    Go "Yerinde", "B1:B3", "", "X_SayiyaYerinde"
    Go "Yerinde", "C1:C2", "", "X_TariheYerinde"
    Go "Yerinde", "E1", "01.03.2026~05.03.2026~2", "X_TarihAraligi"
    ' iliski: Liste.Kod -> Urun.Kod, Ad ve Kategori getir
    Print #1, "END"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA: " & Err.Number & " " & Err.Description & " satir " & Erl
    Close #1
End Sub
Public Sub RunList(ByVal outPath As String)
    Dim ws As Object, c As Long, sp As GSpec, ok As Boolean
    Open outPath For Output As #1
    On Error GoTo Bad
    ActiveWorkbook.Worksheets("Satis").Activate
    ActiveWorkbook.Worksheets("Satis").Range("B5").Select
    If ProfileActive() Then
        CalcSheet ActiveWorkbook
        BuildListSheet ActiveWorkbook
        Dim list() As GSpec, n As Long, i As Long
        n = EnumSpecs(list)
        Print #1, "N|" & n
        For i = 1 To n
            If i <= 3 Or i Mod 97 = 0 Then Print #1, "ROW|" & list(i).Kind & "|" & SpecText(list(i)) & "|" & KindLabel(list(i)) & "|" & SpecHay(list(i))
        Next i
        ok = SpecFromKey(SpecKey(list(5)), sp)
        Print #1, "KEY|" & ok & "|" & (SpecKey(sp) = SpecKey(list(5)))
        ok = SpecFromKey("bar" & vbTab & "Yok" & vbTab & vbTab & vbTab & "sum" & vbTab & vbTab & "0", sp)
        Print #1, "KEYBAD|" & ok
        Print #1, "ANS|" & AnswerNo("2", 3, 1) & "|" & AnswerNo("9", 3, 1) & "|" & AnswerNo("", 3, 1) & "|" & AnswerNo(" 3 ", 3, 1)
        Print #1, "GR|" & GrainsFor(10) & "|" & GrainsFor(100) & "|" & GrainsFor(800) & "|" & GrainsFor(2000)
    End If
    Print #1, "END"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA: " & Err.Number & " " & Err.Description & " satir " & Erl
    Close #1
End Sub

Public Sub RunNew(ByVal outPath As String)
    Open outPath For Output As #1
    On Error GoTo Bad
    Print #1, "PAIR|" & PairsFormula("A2", "Ege:Bati;Marmara:Kuzey", "Diger")
    Print #1, "PAIRBAD|" & PairsFormula("A2", "abc", "Diger")
    Print #1, "GEO|" & GeoShare("Izmir" & vbLf & "Ankara" & vbLf & "Bursa" & vbLf) & "|" & GeoShare("Ege" & vbLf & "Marmara" & vbLf) & "|" & GeoShare("İstanbul" & vbLf & "Şanlıurfa" & vbLf & "Foo" & vbLf)
    ActiveWorkbook.Worksheets("Satis").Activate
    ActiveWorkbook.Worksheets("Satis").Range("B5").Select
    If ProfileActive() Then
        Dim sp As GSpec, m As String
        m = ParseChartText("şehir haritası tutar", sp)
        Print #1, "MAP|" & sp.Kind & "|" & sp.X & "|" & sp.Y & "|" & sp.Agg & "|" & SpecText(sp) & "|" & m
        Dim list() As GSpec, n As Long, i As Long, c As Long
        n = EnumSpecs(list)
        For i = 1 To n
            If list(i).Kind = "map" Then c = c + 1
        Next i
        Print #1, "MAPN|" & c
    End If
    Dim k As Variant, items As Variant
    Go "Yeni", "A2", " ", "F_Bul"
    Go "Yeni", "A2", "-", "F_Oncesi"
    Go "Yeni", "A2", "-", "F_Sonrasi"
    Go "Yeni", "A2", "", "F_IlkKelime"
    Go "Yeni", "A2", "", "F_SonKelime"
    Go "Yeni", "A2", "", "F_KelimeSay"
    Go "Yeni", "H2", "", "F_BosMu"
    Go "Yeni", "B2", "", "F_SayiMi"
    Go "Yeni", "B2", "10~50", "F_Arada"
    Go "Yeni", "A2", "Ali Veli-Can:Birinci;Ayse:Ikinci~Diger", "F_Esle"
    Go "Yeni", "B2", "*~Yeni!C2", "F_IkiSutun"
    Go "Yeni", "B2", "1~Yeni!C2~E~Yeni!E2", "F_SatirHesap"
    Go "Yeni", "B2", "", "F_Karekok"
    Go "Yeni", "B2", "2", "F_Kuvvet"
    Go "Yeni", "B2", "10", "F_Tavan"
    Go "Yeni", "B2", "10", "F_Taban"
    Go "Yeni", "D2", "", "F_AyAdi"
    Go "Yeni", "D2", "", "F_GunAdi"
    Go "Yeni", "D2", "", "F_YilAy"
    Go "Yeni", "D2", "5", "F_IsGunuEkle"
    Go "Yeni", "E2", "Yeni!F2~Yeni!G2", "F_TarihYap"
    Go "Yeni", "D2", "", "F_Yas"
    Go "Yeni", "B2", "32,5", "F_Kur"
    Go "Yeni", "B2", "20", "F_KdvDahil"
    Go "Yeni", "B2", "20", "F_KdvHaric"
    Go "Yeni", "B2", "3~12", "F_Taksit"
    Go "Yeni", "C2", "", "F_EnCok"
    Print #1, "END"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA: " & Err.Number & " " & Err.Description & " satir " & Erl
    Close #1
End Sub

Public Sub RunAnaliz(ByVal outPath As String, ByVal q As String, ByVal sn As String)
    Open outPath For Output As #1
    On Error GoTo Bad
    Print #1, "AY|" & MonthOfValue("Şubat") & "|" & MonthOfValue(3) & "|" & MonthOfValue("Ara") & "|" & MonthOfValue("x") & "|" & MonthOfValue("12")
    Go "Maliyet", "A2", q, "G_Analiz"
    Print #1, "END " & ActiveSheet.Name
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA: " & Err.Number & " " & Err.Description & " satir " & Erl
    Close #1
End Sub

Public Sub RunKup(ByVal outPath As String)
    Dim v As Variant
    Open outPath For Output As #1
    v = KupValues(" Ekim 2026 ; Kasım 2026;; ")
    Print #1, "VALS|" & UBound(v) & "|" & v(0) & "|" & v(1)
    v = KupValues("[Tarih].[Ay].&[202610]")
    Print #1, "ONE|" & UBound(v) & "|" & v(0)
    Print #1, "ALL|" & KupIsAll("Tümü") & "|" & KupIsAll(" hepsi ") & "|" & KupIsAll("(All)") & "|" & KupIsAll("Ekim")
    Print #1, "TECH|" & KupIsTech("[Tarih].[Ay].&[1]") & "|" & KupIsTech("Ekim")
    Print #1, "ORI|" & KupOrient(3) & "|" & KupOrient(0)
    Print #1, "END"
    Close #1
End Sub
