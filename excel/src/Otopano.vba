Attribute VB_Name = "Otopano"
Option Explicit
Private mScanSkipped As Long

' Otopano: aynı biçimdeki Excel/CSV dosyalarını birleştirir, temizler, pano kurar.
' Excel 2010 ve sonrası (Windows). Harici kütüphane veya Power Query gerektirmez.
' Kaynak dosyalar salt okunur açılır ve asla değiştirilmez.

Private Const HAS_RIBBON As Boolean = True
Private Const SH_CTRL As String = "Otopano"
Private Const SH_FILTER As String = "Filtre"
Private Const SH_COLS As String = "Sutunlar"
Private Const SH_REPORT As String = "Rapor"
Private Const SH_LISTS As String = "Listeler"
Private Const CTRL_FIRST As Long = 10
Private Const FILTER_FIRST As Long = 4
Private Const FILTER_ROWS As Long = 30
Private Const MENU_TAG As String = "OtopanoMenu"
Private Const MAX_ROWS As Long = 1048000
Private mMtV() As String ' okunan metin dosyasının alanları
Private mMtS() As Long ' satırların ilk alanı
Private mMtF As Long ' alan sayısı
Private mMtR As Long ' satır sayısı

Private Const K_NUM As Long = 1
Private Const K_DATE As Long = 2
Private Const K_CAT As Long = 3
Private Const K_TEXT As Long = 4
Private Const K_ID As Long = 5
Private Const K_CLOCK As Long = 6

Private Type ColInfo
    Nm As String
    Kind As Long
    AutoKind As Long
    AggSum As Boolean
    Missing As Long
    Invalid As Long
    Uniq As Long
    Unit As String
    MergedKeys As Long
    Ordered As Boolean
    Dec As String
    MinV As Double
    MaxV As Double
    BadAt As String
    KodNot As String
    KodSor As Boolean
    SepSor As Boolean
    Exp As Boolean
End Type

Private mMissing As String
Private mFoldM As Object
Private mStripM As Object
Private mSrcRow() As Long
Private mSrcNo() As Long
Private mKodSor As String
Private mSepSor As String
Private mMemoOff As Boolean
' Sözlük kurulamadıysa (Mac, LibreOffice) True. Tür her aramada TypeName ile sorulmaz: Excel'de Dictionary için
' tek TypeName 0,5 ms sürer, 5.000 satırlık listede özet 3 dakikayı buluyordu (Excel denemesi, 22 Aralık 2026)
Private mColl As Boolean
Private mWasCalc As Long
Private mWasScreen As Boolean
Private mWasEvents As Boolean
Private mWasAlerts As Boolean
Private mWasSec As Long
Private mBusy As Boolean
Private mChartErrors As Long

' ---------- Metin ---------

Public Function TX(ByVal s As String) As String
    ' Kaynak kod ASCII kalsın diye Türkçe harfler \uXXXX olarak saklanır.
    Dim p As Long, r As String
    p = InStr(s, "\u")
    If p = 0 Then
        TX = s
        Exit Function
    End If
    r = ""
    Do While p > 0
        r = r & Left$(s, p - 1) & ChrW$(CLng("&H" & Mid$(s, p + 2, 4)))
        s = Mid$(s, p + 6)
        p = InStr(s, "\u")
    Loop
    TX = r & s
End Function

' Aynı metin tabloda binlerce kez geçer; Fold ve StripNum sonucu saklanır
Private Function MemoReady(ByRef d As Object) As Boolean
    If mMemoOff Then Exit Function
    If d Is Nothing Then
        Set d = NewMap()
        If mColl Then
            Set d = Nothing
            mMemoOff = True
            Exit Function
        End If
    End If
    MemoReady = True
End Function

Private Sub MemoPut(ByVal d As Object, ByVal k As String, ByVal v As String)
    If d.Count > 20000 Then d.RemoveAll
    d.Item(k) = v
End Sub

Public Function Fold(ByVal s As String) As String
    If Len(s) = 0 Then Exit Function
    If Len(s) <= 60 Then
        If MemoReady(mFoldM) Then
            If mFoldM.Exists(s) Then
                Fold = mFoldM.Item(s)
            Else
                Fold = FoldRaw(s)
                MemoPut mFoldM, s, Fold
            End If
            Exit Function
        End If
    End If
    Fold = FoldRaw(s)
End Function

Private Function FoldRaw(ByVal s As String) As String
    Dim r As String
    r = s
    r = Replace(r, ChrW$(304), "i")
    r = Replace(r, ChrW$(305), "i")
    r = Replace(r, ChrW$(350), "s")
    r = Replace(r, ChrW$(351), "s")
    r = Replace(r, ChrW$(286), "g")
    r = Replace(r, ChrW$(287), "g")
    r = Replace(r, ChrW$(220), "u")
    r = Replace(r, ChrW$(252), "u")
    r = Replace(r, ChrW$(214), "o")
    r = Replace(r, ChrW$(246), "o")
    r = Replace(r, ChrW$(199), "c")
    r = Replace(r, ChrW$(231), "c")
    r = Replace(r, ChrW$(775), "")
    FoldRaw = LCase$(CleanSpaces(r))
End Function

Public Function CleanSpaces(ByVal s As String) As String
    Dim r As String
    r = s
    r = Replace(r, ChrW$(160), " ")
    r = Replace(r, ChrW$(8239), " ")
    r = Replace(r, vbTab, " ")
    r = Replace(r, vbCr, " ")
    r = Replace(r, vbLf, " ")
    r = Trim$(r)
    Do While InStr(r, "  ") > 0
        r = Replace(r, "  ", " ")
    Loop
    CleanSpaces = r
End Function

Public Function IsMissingToken(ByVal s As String) As Boolean
    If Len(s) = 0 Then
        IsMissingToken = True
        Exit Function
    End If
    If Len(s) > 10 Then Exit Function
    If Len(mMissing) = 0 Then
        mMissing = "|-|--|---|n/a|na|nan|null|none|nil|#n/a|#yok|#ref!|#value!|#deger!|#bos!|#sayi/0!|#div/0!|?|.|error|#error|unknown|undefined|missing|" & ChrW$(8212) & "|" & ChrW$(8211) & "|"
    End If
    If InStr(s, "|") > 0 Then Exit Function
    IsMissingToken = InStr(mMissing, "|" & Fold(s) & "|") > 0
End Function

' Hücre değerini ortak biçime getirir: Empty, String, Double veya Date
Public Function NormCell(ByVal v As Variant) As Variant
    Select Case VarType(v)
        Case vbEmpty, vbNull, vbError
            NormCell = Empty
        Case vbString
            Dim s As String
            s = CleanSpaces(CStr(v))
            If IsMissingToken(s) Then
                NormCell = Empty
            Else
                NormCell = s
            End If
        Case vbDate
            NormCell = v
        Case vbBoolean
            If v Then
                NormCell = "Evet"
            Else
                NormCell = "Hayır"
            End If
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            NormCell = CDbl(v)
        Case Else
            NormCell = Empty
    End Select
End Function

' ---------- Hızlı arama: Windows'ta sözlük, diğerlerinde Collection ----------

Private Function NewMap() As Object
    Dim d As Object
    On Error Resume Next
    Set d = CreateObject("Scripting.Dictionary")
    On Error GoTo 0
    If d Is Nothing Then
        mColl = True
        Set NewMap = New Collection
    Else
        Set NewMap = d
    End If
End Function

Private Function MapGet(ByVal m As Object, ByVal k As String) As Long
    ' Bulunamazsa 0 döner. Değerler 1 ve üstü tamsayıdır.
    If Not mColl Then
        If m.Exists(k) Then MapGet = m.Item(k)
    Else
        On Error Resume Next
        MapGet = m.Item("k" & k)
        If Err.Number <> 0 Then
            Err.Clear
            MapGet = 0
        End If
        On Error GoTo 0
    End If
End Function

Private Sub MapSet(ByVal m As Object, ByVal k As String, ByVal v As Long)
    If Not mColl Then
        m.Item(k) = v
    Else
        On Error Resume Next
        m.Remove "k" & k
        Err.Clear
        On Error GoTo 0
        m.Add v, "k" & k
    End If
End Sub

' ---------- Sayı ----------

Private Function StripPrefix(ByVal s As String, ByVal token As String) As String
    If LCase$(Left$(s, Len(token))) = token Then
        StripPrefix = Mid$(s, Len(token) + 1)
    Else
        StripPrefix = s
    End If
End Function

Private Function StripSuffix(ByVal s As String, ByVal token As String) As String
    If LCase$(Right$(s, Len(token))) = token Then
        StripSuffix = Left$(s, Len(s) - Len(token))
    Else
        StripSuffix = s
    End If
End Function

Private Function StripNum(ByVal v As String) As String
    If Len(v) = 0 Then Exit Function
    If Len(v) <= 40 Then
        If MemoReady(mStripM) Then
            If mStripM.Exists(v) Then
                StripNum = mStripM.Item(v)
            Else
                StripNum = StripNumRaw(v)
                MemoPut mStripM, v, StripNum
            End If
            Exit Function
        End If
    End If
    StripNum = StripNumRaw(v)
End Function

Private Function StripNumRaw(ByVal v As String) As String
    Dim s As String, i As Long, toks As Variant, p As Long
    s = v
    s = Replace(s, " ", "")
    s = Replace(s, ChrW$(160), "")
    s = Replace(s, ChrW$(8239), "")
    toks = Array(ChrW$(8378), "$", ChrW$(8364), ChrW$(163), "%", "tl", "try", "usd", "eur", "gbp")
    For i = LBound(toks) To UBound(toks)
        s = StripPrefix(s, CStr(toks(i)))
        s = StripSuffix(s, CStr(toks(i)))
    Next i
    ' Sayının başındaki ya da sonundaki tipografik eksi (U+2212, kısa çizgi) düz eksi olur
    p = 1
    If Left$(s, 1) = "(" Then p = 2
    If Len(s) > p Then
        If TypoMinus(Mid$(s, p, 1)) And InStr("0123456789.,", Mid$(s, p + 1, 1)) > 0 Then s = Left$(s, p - 1) & "-" & Mid$(s, p + 1)
        If TypoMinus(Right$(s, 1)) And InStr("0123456789", Mid$(s, Len(s) - 1, 1)) > 0 Then s = Left$(s, Len(s) - 1) & "-"
    End If
    StripNumRaw = s
End Function

Private Function TypoMinus(ByVal ch As String) As Boolean
    Select Case AscW(ch) And 65535
        Case 8208 To 8211, 8722, 65112, 65123, 65293
            TypoMinus = True
    End Select
End Function

Private Function OnlyDigits(ByVal s As String) As Boolean
    Dim i As Long, c As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If c < 48 Or c > 57 Then Exit Function
    Next i
    OnlyDigits = True
End Function

' Birden çok ayraç yalnız geçerli binlik yazımında sayıdır: ilk öbek 1-3 hane ve sıfırla başlamaz, sonrakiler üç hane, en çok bir
' ondalık kısım (1.250.000, 1.250,50; virgülle Hint yazımı 12,34,567). 150.6.19.177, 14..75 ve 4.5.6,7 sayı değildir. Web'deki eşi: GROUPED
Private Function GroupedOk(ByVal s As String) As Boolean
    Dim p As Variant, i As Long, n As Long, g As String, a As Boolean, b As Boolean
    If CountChar(s, ".") + CountChar(s, ",") < 2 Then
        GroupedOk = True
        Exit Function
    End If
    If CountChar(s, ".") > 0 And CountChar(s, ",") > 0 Then
        i = InStrRev(s, ".")
        g = ","
        If InStrRev(s, ",") > i Then
            i = InStrRev(s, ",")
            g = "."
        End If
        If Not OnlyDigits(Mid$(s, i + 1)) Then Exit Function
        s = Left$(s, i - 1)
    ElseIf CountChar(s, ".") > 0 Then
        g = "."
    Else
        g = ","
    End If
    p = Split(s, g)
    n = UBound(p)
    If n < 1 Or Left$(s, 1) = "0" Then Exit Function
    a = Len(p(0)) <= 3
    b = (g = "," And n > 1 And Len(p(0)) <= 2)
    For i = 0 To n
        If Not OnlyDigits(CStr(p(i))) Then Exit Function
        If i > 0 Then
            If Len(p(i)) <> 3 Then a = False
            If Len(p(i)) <> IIf(i = n, 3, 2) Then b = False
        End If
    Next i
    GroupedOk = a Or b
End Function

' 10E4, 1E5, 2E3: rakam, E, rakam. Raf ve ürün kodu böyle yazılır; sayıya dönünce 10E4 ile 1E5 aynı 100000 oluyordu. Sütundaki sayı yazımlı
' değerlerin hepsi düz rakam ya da bu biçimdeyse koddur; 1,5E+06 ya da 1E+05 gibi tek değer sütunu sayı yapar. Web'deki eşi: expCode, expColumn
Public Function ExpCode(ByVal s As String) As Boolean
    Dim p As Long
    s = Trim$(s)
    p = InStr(1, s, "e", vbTextCompare)
    If p < 2 Or p = Len(s) Then Exit Function
    ExpCode = OnlyDigits(Left$(s, p - 1)) And OnlyDigits(Mid$(s, p + 1))
End Function

' Seçili hücreler 10E4 gibi kodlar mı: "sayıya çevir" bunlara dokunmaz
Public Function RangeExp(ByVal rng As Object) As Boolean
    Dim c As Object, k As Boolean, s As String, g As String
    For Each c In rng.Cells
        If VarType(c.Value) = vbDouble Then
            If c.Value < 0 Or c.Value <> Int(c.Value) Then Exit Function
        ElseIf VarType(c.Value) = vbString Then
            s = CStr(c.Value)
            If ExpCode(s) Then
                k = True
            ElseIf NumShape(s, g) Then
                If Not OnlyDigits(Trim$(s)) Then Exit Function
            End If
        End If
    Next c
    RangeExp = k
End Function

' Yalnız rakam ve en az iki nokta: hesap ve malzeme kodu, sürüm numarası, ama 1.250.000 da böyledir
Private Function Dotted(ByVal s As String) As Boolean
    Dim p As Variant, i As Long
    p = Split(Trim$(s), ".")
    If UBound(p) < 2 Then Exit Function
    For i = 0 To UBound(p)
        If Not OnlyDigits(CStr(p(i))) Then Exit Function
    Next i
    Dotted = True
End Function

Public Function LooksNumeric(ByVal v As String) As Boolean
    Dim g As String
    If NumShape(v, g) Then LooksNumeric = GroupedOk(g)
End Function

' Rakam, nokta ve virgülden oluşan yazı (kod da böyledir); g: işaret ve üs dışında kalan gövde
Private Function NumShape(ByVal v As String, ByRef g As String) As Boolean
    Dim s As String, i As Long, ch As String, p As Long, e As String
    If Not (v Like "*[0-9]*") Then Exit Function
    s = StripNum(v)
    If Left$(s, 1) = "(" And Right$(s, 1) = ")" Then s = Mid$(s, 2, Len(s) - 2)
    If Right$(s, 1) = "-" Then s = Left$(s, Len(s) - 1)
    If Left$(s, 1) = "-" Or Left$(s, 1) = "+" Then s = Mid$(s, 2)
    p = InStr(1, s, "e", vbTextCompare)
    If p > 1 Then
        e = Mid$(s, p + 1)
        If Left$(e, 1) = "-" Or Left$(e, 1) = "+" Then e = Mid$(e, 2)
        If Not OnlyDigits(e) Then Exit Function
        s = Left$(s, p - 1)
    End If
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr("0123456789.,", ch) = 0 Then Exit Function
    Next i
    If Not OnlyDigits(Right$(s, 1)) Then Exit Function
    If Not OnlyDigits(Replace(Replace(s, ".", ""), ",", "")) Then Exit Function
    g = s
    NumShape = True
End Function

Private Function CountChar(ByVal s As String, ByVal ch As String) As Long
    CountChar = Len(s) - Len(Replace(s, ch, ""))
End Function

Private Function GroupedThree(ByVal s As String, ByVal sep As String) As Boolean
    ' 1.234 veya 12,500 kalıbı: ayraçtan sonra tam üç rakam, başta 1-9
    Dim p As Long
    p = InStr(s, sep)
    If p < 2 Or p > 4 Then Exit Function
    If Left$(s, 1) = "0" Then Exit Function
    If Len(s) - p <> 3 Then Exit Function
    GroupedThree = OnlyDigits(Left$(s, p - 1)) And OnlyDigits(Mid$(s, p + 1))
End Function

Public Function DecimalVote(ByVal v As String) As String
    Dim t As String, c As Long, d As Long
    t = StripNum(v)
    t = Replace(Replace(Replace(Replace(t, "(", ""), ")", ""), "+", ""), "-", "")
    c = CountChar(t, ",")
    d = CountChar(t, ".")
    If c > 0 And d > 0 Then
        If InStrRev(t, ",") > InStrRev(t, ".") Then DecimalVote = "," Else DecimalVote = "."
    ElseIf c > 1 Then
        DecimalVote = "."
    ElseIf d > 1 Then
        DecimalVote = ","
    ElseIf c = 1 Then
        If GroupedThree(t, ",") Then DecimalVote = "?," Else DecimalVote = ","
    ElseIf d = 1 Then
        If GroupedThree(t, ".") Then DecimalVote = "?." Else DecimalVote = "."
    End If
End Function

' "1.234" binlik mi ondalık mı: sütundaki öteki sayıların yazımı karar verir (web'deki eşi: sepTally, sepRule).
' k: nokta 0-5, virgül 6-11. +0 iki anlamlı değer, +1 ayracın binlik olduğunu gösteren yazım (1.234,50), +2/+3/+4 bir, iki, üç ve çok ondalık hane,
' +5 iki haneli ve binliksiz (4321.50)
Public Sub SepTally(ByVal s As String, ByRef k() As Long)
    Dim vt As String, t As String, o As String, p As Long, n As Long, b As Long
    vt = DecimalVote(s)
    If Len(vt) = 0 Then Exit Sub
    If Right$(vt, 1) = "," Then b = 6
    If Len(vt) = 2 Then
        k(b) = k(b) + 1
        Exit Sub
    End If
    t = Replace(Replace(Replace(Replace(StripNum(s), "(", ""), ")", ""), "+", ""), "-", "")
    If vt = "," Then o = "." Else o = ","
    If InStr(t, o) > 0 Then k(7 - b) = k(7 - b) + 1
    p = InStr(t, vt)
    If p = 0 Then Exit Sub
    n = Len(t) - p
    If n > 2 Then
        k(b + 4) = k(b + 4) + 1
    ElseIf n < 2 Then
        k(b + 2) = k(b + 2) + 1
    Else
        k(b + 3) = k(b + 3) + 1
        If p > 4 And InStr(t, o) = 0 Then k(b + 5) = k(b + 5) + 1
    End If
End Sub

' Web'deki eşi sepRule. "C": iki anlamlı değer oylamaya rağmen binliktir. Kesin kanıt aynı ayracı binlik kullanan hücredir (1.234,50); yalnız Türkçe
' arayüzde noktalı yazımda hep dört haneli ve iki kuruşlu tutarlar da yeter (4321.50; en az iki tane ve iki anlamlıların dörtte biri kadar).
' "D" / "B": okuma değişmez (ondalık / binlik) ama kesin değildir, söylenir. tie: dosyanın geri kalanı da ayracı göstermiyor
Public Function SepRule(ByRef k() As Long, ByVal decSep As String, ByVal tie As Boolean) As String
    Dim b As Long, o As Long, bin As String
    If decSep = "," Then b = 6
    o = 6 - b
    bin = T2(".", ",")
    If k(b) > 0 Then
        If k(o + 1) > 0 And k(b + 1) = 0 Then Exit Function
        If k(o) = 0 And k(o + 1) = 0 And k(b + 4) = 0 Then
            If k(b + 1) > 0 Or (decSep = "." And bin = "." And k(b + 2) = 0 And k(b + 5) > 1 And k(b + 5) = k(b + 3) And k(b + 5) * 4 >= k(b)) Then
                SepRule = "C"
                Exit Function
            End If
        End If
        If k(o) > 0 Or k(b + 1) > 0 Then
            SepRule = "D"
        ElseIf k(b + 4) = 0 And (decSep = bin Or (k(b + 3) > 0 And k(b + 2) = 0)) Then
            SepRule = "D"
        End If
        Exit Function
    End If
    If k(o) = 0 Or k(o + 1) > 0 Then Exit Function
    If k(o + 2) + k(o + 3) + k(o + 4) > 0 Then
        SepRule = "B"
    ElseIf tie And decSep = bin And k(b + 2) + k(b + 3) + k(b + 4) = 0 Then
        SepRule = "B"
    End If
End Function

Public Function OtherSep(ByVal decSep As String) As String
    If decSep = "," Then OtherSep = "." Else OtherSep = ","
End Function

Public Function ParseNum(ByVal v As Variant, ByVal decSep As String) As Variant
    Dim t As String, neg As Boolean
    ParseNum = Empty
    If VarType(v) = vbDouble Then
        ParseNum = v
        Exit Function
    End If
    If VarType(v) <> vbString Then Exit Function
    If Not LooksNumeric(CStr(v)) Then Exit Function
    t = StripNum(CStr(v))
    If Left$(t, 1) = "(" And Right$(t, 1) = ")" Then
        neg = True
        t = Mid$(t, 2, Len(t) - 2)
    End If
    If Right$(t, 1) = "-" Then
        neg = True
        t = Left$(t, Len(t) - 1)
    End If
    ' Değerin kendisi ayracı belli ediyorsa sütun genelindeki tahmini geçersiz kılar
    If CountChar(t, ",") > 0 And CountChar(t, ".") > 0 Then
        If InStrRev(t, ",") > InStrRev(t, ".") Then decSep = "," Else decSep = "."
    ElseIf CountChar(t, ",") > 1 Then
        decSep = "."
    ElseIf CountChar(t, ".") > 1 Then
        decSep = ","
    ' Tek ayraç geçerli binlik yazımı değilse ("2331.40") ondalıktır; sütunun geri kalanı öteki yazımda olsa bile
    ElseIf CountChar(t, ",") = 1 Then
        If Not GroupedThree(Replace(Replace(t, "-", ""), "+", ""), ",") Then decSep = ","
    ElseIf CountChar(t, ".") = 1 Then
        If Not GroupedThree(Replace(Replace(t, "-", ""), "+", ""), ".") Then decSep = "."
    End If
    If decSep = "," Then
        t = Replace(t, ".", "")
        t = Replace(t, ",", ".")
    Else
        t = Replace(t, ",", "")
    End If
    If CountChar(t, ".") > 1 Then Exit Function
    If neg Then ParseNum = -Abs(Val(t)) Else ParseNum = Val(t)
End Function

Private Function DetectUnit(ByRef data As Variant, ByVal c As Long, ByVal nRows As Long) As String
    Dim counts(0 To 4) As Long, r As Long, s As String, n As Long, i As Long, best As Long
    For r = 1 To nRows
        If VarType(data(r, c)) = vbString Then
            s = LCase$(CStr(data(r, c)))
            n = n + 1
            If InStr(s, ChrW$(8378)) > 0 Or Right$(s, 2) = "tl" Or Right$(s, 3) = "try" Or Left$(s, 2) = "tl" Then
                counts(0) = counts(0) + 1
            ElseIf InStr(s, "$") > 0 Or InStr(s, "usd") > 0 Then
                counts(1) = counts(1) + 1
            ElseIf InStr(s, ChrW$(8364)) > 0 Or InStr(s, "eur") > 0 Then
                counts(2) = counts(2) + 1
            ElseIf InStr(s, ChrW$(163)) > 0 Or InStr(s, "gbp") > 0 Then
                counts(3) = counts(3) + 1
            ElseIf InStr(s, "%") > 0 Then
                counts(4) = counts(4) + 1
            End If
        End If
    Next r
    best = 0
    For i = 1 To 4
        If counts(i) > counts(best) Then best = i
    Next i
    If n = 0 Or counts(best) < n * 0.5 Then Exit Function
    DetectUnit = Array(ChrW$(8378), "$", ChrW$(8364), ChrW$(163), "%")(best)
End Function

' ---------- Tarih ----------

Private Function SafeSerial(ByVal y As Long, ByVal m As Long, ByVal d As Long) As Variant
    SafeSerial = Empty
    If y < 1900 Or y > 2100 Or m < 1 Or m > 12 Or d < 1 Or d > 31 Then Exit Function
    Dim x As Date
    x = DateSerial(y, m, d)
    If Month(x) <> m Or Day(x) <> d Then Exit Function
    SafeSerial = CDbl(x)
End Function

Private Function MonthIndex(ByVal w As String) As Long
    Dim names As Variant, i As Long, f As String
    f = Fold(w)
    If Right$(f, 1) = "." Then f = Left$(f, Len(f) - 1)
    If Len(f) < 3 Then Exit Function
    names = Array("ocak", "subat", "mart", "nisan", "mayis", "haziran", "temmuz", "agustos", "eylul", "ekim", "kasim", "aralik")
    For i = 0 To 11
        If f = names(i) Or f = Left$(names(i), 3) Then
            MonthIndex = i + 1
            Exit Function
        End If
    Next i
    names = Array("january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december")
    For i = 0 To 11
        If f = names(i) Or f = Left$(names(i), 3) Then
            MonthIndex = i + 1
            Exit Function
        End If
    Next i
End Function

Private Function DatePart3(ByVal s As String, ByRef a As String, ByRef b As String, ByRef c As String) As Boolean
    ' a.b.c, a/b/c veya a-b-c parçalarına ayırır (ayraçlar aynı olmak zorunda değil)
    Dim t As String, parts As Variant
    t = Replace(Replace(s, "/", "."), "-", ".")
    parts = Split(t, ".")
    If UBound(parts) <> 2 Then Exit Function
    a = parts(0)
    b = parts(1)
    c = parts(2)
    DatePart3 = OnlyDigits(a) And OnlyDigits(b) And OnlyDigits(c)
End Function

Public Function ParseDateText(ByVal raw As String, ByVal order As String) As Variant
    Dim s As String, head As String, p As Long, a As String, b As String, c As String, y As Long
    Dim words As Variant, m As Long
    ParseDateText = Empty
    s = Trim$(raw)
    If Len(s) < 6 Or Len(s) > 30 Then Exit Function
    If Not (s Like "*[0-9]*") Then Exit Function
    head = s
    p = InStr(head, "T")
    If p = 11 Then head = Left$(head, 10)
    p = InStr(head, " ")
    If p > 0 And OnlyDigits(Left$(head, 1)) And (InStr(Left$(head, p), ".") > 0 Or InStr(Left$(head, p), "-") > 0 Or InStr(Left$(head, p), "/") > 0) Then head = Left$(head, p - 1)
    If DatePart3(head, a, b, c) Then
        If Len(a) = 4 Then
            ParseDateText = SafeSerial(CLng(a), CLng(b), CLng(c))
        ElseIf Len(c) = 4 Or Len(c) = 2 Then
            y = CLng(c)
            If y < 100 Then
                If y < 70 Then y = y + 2000 Else y = y + 1900
            End If
            If order = "mdy" Then
                ParseDateText = SafeSerial(y, CLng(a), CLng(b))
            Else
                ParseDateText = SafeSerial(y, CLng(b), CLng(a))
            End If
        End If
        Exit Function
    End If
    If Len(s) = 7 And Mid$(s, 5, 1) = "-" Then
        If OnlyDigits(Left$(s, 4)) And OnlyDigits(Right$(s, 2)) Then ParseDateText = SafeSerial(CLng(Left$(s, 4)), CLng(Right$(s, 2)), 1)
        Exit Function
    End If
    s = Replace(Replace(CleanSpaces(s), ",", " "), "  ", " ")
    words = Split(s, " ")
    If UBound(words) = 2 Then
        If OnlyDigits(Replace(CStr(words(0)), ".", "")) And OnlyDigits(CStr(words(2))) Then
            m = MonthIndex(CStr(words(1)))
            If m > 0 Then ParseDateText = SafeSerial(CLng(words(2)), m, CLng(Replace(CStr(words(0)), ".", "")))
        ElseIf OnlyDigits(CStr(words(1))) And OnlyDigits(CStr(words(2))) Then
            m = MonthIndex(CStr(words(0)))
            If m > 0 Then ParseDateText = SafeSerial(CLng(words(2)), m, CLng(words(1)))
        End If
    ElseIf UBound(words) = 1 Then
        If OnlyDigits(CStr(words(1))) And Len(words(1)) = 4 Then
            m = MonthIndex(CStr(words(0)))
            If m > 0 Then ParseDateText = SafeSerial(CLng(words(1)), m, 1)
        End If
    End If
End Function

Public Function DateOrderOf(ByRef data As Variant, ByVal c As Long, ByVal nRows As Long) As String
    Dim r As Long, dmy As Long, mdy As Long, a As String, b As String, x As String, s As String, lim As Long
    lim = nRows
    If lim > 5000 Then lim = 5000
    For r = 1 To lim
        If VarType(data(r, c)) = vbString Then
            s = CStr(data(r, c))
            If InStr(s, " ") > 0 Then s = Left$(s, InStr(s, " ") - 1)
            If DatePart3(s, a, b, x) Then
                If Len(a) <= 2 Then
                    If CLng(a) > 12 Then
                        dmy = dmy + 1
                    ElseIf CLng(b) > 12 Then
                        mdy = mdy + 1
                    End If
                End If
            End If
        End If
    Next r
    If mdy > dmy Then
        DateOrderOf = "mdy"
    ElseIf dmy > mdy Then
        DateOrderOf = "dmy"
    Else
        DateOrderOf = GuessOrder(data, c, lim)
    End If
End Function

' Günlerin hepsi 12 ve altındaysa sıra değerden anlaşılmaz (1/1/2024, 2/1/2024 ... 12/1/2024 ABD'de aylık listedir).
' Tarayıcı sürümündeki guessOrder ile aynı: hep aynı kalan parça gündür; nokta varsa gün.ay; sonra bilgisayarın tarih ayarı.
Private Function GuessOrder(ByRef data As Variant, ByVal c As Long, ByVal lim As Long) As String
    Dim r As Long, s As String, a As String, b As String, x As String, i As Long
    Dim sa(1 To 12) As Boolean, sb(1 To 12) As Boolean, na As Long, nb As Long, dot As Boolean, pm As Boolean
    GuessOrder = "dmy"
    For r = 1 To lim
        If VarType(data(r, c)) = vbString Then
            s = Trim$(CStr(data(r, c)))
            If LCase$(Right$(s, 3)) = " am" Or LCase$(Right$(s, 3)) = " pm" Then pm = True
            If InStr(s, " ") > 0 Then s = Left$(s, InStr(s, " ") - 1)
            If DatePart3(s, a, b, x) Then
                If Len(a) <= 2 Then
                    If CLng(a) >= 1 And CLng(a) <= 12 And CLng(b) >= 1 And CLng(b) <= 12 Then
                        sa(CLng(a)) = True
                        sb(CLng(b)) = True
                        If InStr(s, ".") > 0 Then dot = True
                    End If
                End If
            End If
        End If
    Next r
    For i = 1 To 12
        If sa(i) Then na = na + 1
        If sb(i) Then nb = nb + 1
    Next i
    If na = 0 Then Exit Function
    If na >= 3 And nb = 1 Then
        GuessOrder = "mdy"
    ElseIf (nb >= 3 And na = 1) Or dot Then
        GuessOrder = "dmy"
    ElseIf pm Then
        GuessOrder = "mdy"
    ElseIf LocalMDY() Then
        GuessOrder = "mdy"
    End If
End Function

' Tek bir metindeki ondalık ayraç. "1,234" gibi iki türlü okunabilen yazımda arayüz dili belirler:
' İngilizcede virgül binliktir (1234), Türkçede nokta binliktir ("1.234" = 1234).
Public Function TextDec(ByVal s As String) As String
    TextDec = DecimalVote(s)
    If TextDec <> "," And TextDec <> "." Then TextDec = T2(",", ".")
End Function

' Seçili hücrelerdeki metin sayıların ortak ondalık ayracı: tek okunuşlu hücreler karar verir, kanıt yoksa arayüz dili.
Public Function RangeDec(ByVal rng As Object) As String
    Dim c As Object, vt As String, nC As Long, nD As Long, i As Long, sk(0 To 11) As Long, dec As String
    For Each c In rng.Cells
        i = i + 1
        If i > 5000 Then Exit For
        If VarType(c.Value) = vbString Then
            If LooksNumeric(CStr(c.Value)) Then
                vt = DecimalVote(CStr(c.Value))
                If vt = "," Then nC = nC + 1
                If vt = "." Then nD = nD + 1
                SepTally CStr(c.Value), sk
            End If
        End If
    Next c
    If nC > nD Then
        RangeDec = ","
    ElseIf nD > nC Then
        RangeDec = "."
    Else
        RangeDec = T2(",", ".")
    End If
    dec = RangeDec
    If SepRule(sk, dec, False) = "C" Then RangeDec = OtherSep(dec)
End Function

' Seçili hücrelerdeki metin tarihlerin gün/ay sırası (tablo okurken kullanılan kural: DateOrderOf)
Public Function RangeOrder(ByVal rng As Object) As String
    Dim c As Object, a() As Variant, i As Long, m As Long
    m = rng.Cells.Count
    If m > 5000 Then m = 5000
    ReDim a(1 To m, 1 To 1)
    For Each c In rng.Cells
        i = i + 1
        If i > m Then Exit For
        If VarType(c.Value) = vbString Then a(i, 1) = c.Value
    Next c
    RangeOrder = DateOrderOf(a, 1, m)
End Function

' Kullanıcının elle yazdığı tek tarih: 12'den büyük parça belli eder, yoksa bilgisayarın tarih ayarı
Public Function TypedOrder(ByVal s As String) As String
    Dim a(1 To 1, 1 To 1) As Variant
    a(1, 1) = s
    TypedOrder = DateOrderOf(a, 1, 1)
End Function

Private Function LocalMDY() As Boolean
    On Error Resume Next
    ' xlDateOrder (32): 0 = ay-gün-yıl
    Dim v As Variant
    v = Application.International(32)
    If Err.Number = 0 Then
        If IsNumeric(v) And Not IsEmpty(v) Then LocalMDY = (CLng(v) = 0)
    End If
    Err.Clear
End Function

' ---------- Sütun adı ipuçları ----------

' InvoiceNo, CustomerID, UnitPrice: boşluksuz yazılmış başlık sözcüklerine ayrılır (tarayıcı sürümüyle aynı kural)
Private Function SplitCamel(ByVal s As String) As String
    Dim i As Long, ch As String, pr As String, o As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If i > 1 Then
            If (ch <> LCase$(ch) Or ch = ChrW$(304)) And pr <> " " Then
                If (pr >= "0" And pr <= "9") Or pr <> UCase$(pr) Then o = o & " "
            End If
        End If
        o = o & ch
        pr = ch
    Next i
    SplitCamel = o
End Function

Private Function NameTokens(ByVal s As String) As Variant
    Dim f As String, i As Long, ch As String, r As String
    f = Fold(s)
    For i = 1 To Len(f)
        ch = Mid$(f, i, 1)
        If InStr("abcdefghijklmnopqrstuvwxyz0123456789", ch) > 0 Then
            r = r & ch
        Else
            r = r & " "
        End If
    Next i
    NameTokens = Split(CleanSpaces(r), " ")
End Function

Private Function TokenHit(ByVal toks As Variant, ByVal exact As String, ByVal prefixes As String) As Boolean
    Dim i As Long, j As Long, pre As Variant, t1 As String
    pre = Split(prefixes, " ")
    For i = LBound(toks) To UBound(toks)
        t1 = CStr(toks(i))
        If Len(t1) > 0 Then
            If InStr(" " & exact & " ", " " & t1 & " ") > 0 Then
                TokenHit = True
                Exit Function
            End If
            For j = LBound(pre) To UBound(pre)
                If Len(pre(j)) > 0 Then
                    If Left$(t1, Len(pre(j))) = pre(j) Then
                        TokenHit = True
                        Exit Function
                    End If
                End If
            Next j
        End If
    Next i
End Function

Private Function IsIdName(ByVal toks As Variant) As Boolean
    IsIdName = TokenHit(toks, "id no kod kodu code numara numarasi number nr tc tckn telefon tel phone sku uuid guid sira rank barkod barcode posta zip plaka eposta email mail iban key anahtar", "")
End Function

' Noktalı değeri kod olan başlıklar (tarayıcıdaki CODE_HEAD ile aynı liste); "Hesap Bakiyesi" ölçüdür, sayılmaz
Private Function IsCodeName(ByVal toks As Variant) As Boolean
    If IsMeasureName(toks) Then Exit Function
    IsCodeName = IsIdName(toks) Or IsRefName(toks) Or TokenHit(toks, "hesap hesabi account gl ledger malzeme material parca part urun product item sku lokasyon location raf adres address seri serial surum version", "")
End Function

' Başka bir kaydı gösteren numara: from_station, "Varış İstasyonu", referred_by. Numarası toplanmaz (tarayıcıdaki refName ile aynı)
Private Function IsRefName(ByVal toks As Variant) As Boolean
    Dim t As String
    If UBound(toks) < 0 Then Exit Function
    t = CStr(toks(UBound(toks)))
    IsRefName = (t = "station" Or t = "istasyon" Or t = "istasyonu" Or (t = "by" And UBound(toks) > 0))
End Function

' Başlık dönem diyorsa değerler de o döneme uymalı: "Kıdem (Yıl)" 0-30 dönem değil ölçüdür (tarayıcıdaki dimFits ile aynı)
Private Function DimFits(ByVal toks As Variant, ByVal mn As Double, ByVal mx As Double, ByVal u As Long) As Boolean
    Dim i As Long
    If TokenHit(toks, "saat hour", "") Then
        ' "Saat" günün saati de olabilir, çalışılan saat de: yalnız başlık başka şey demiyorsa ve gün boyuna yayılıyorsa dönemdir
        For i = LBound(toks) To UBound(toks)
            If Len(CStr(toks(i))) > 0 And InStr(" saat hour of day dilimi gun ", " " & CStr(toks(i)) & " ") = 0 Then Exit Function
        Next i
        DimFits = (mn >= 0 And mx <= 24 And u >= 12)
    ElseIf TokenHit(toks, "yil year", "") Then
        DimFits = (mn >= 1900 And mx <= 2100)
    ElseIf TokenHit(toks, "ay month", "") Then
        DimFits = (mn >= 1 And mx <= 12)
    ElseIf TokenHit(toks, "ceyrek quarter", "") Then
        DimFits = (mn >= 1 And mx <= 4)
    ElseIf TokenHit(toks, "hafta week", "") Then
        DimFits = (mn >= 1 And mx <= 53)
    ElseIf TokenHit(toks, "gun day", "") Then
        DimFits = (mn >= 1 And mx <= 31)
    Else
        DimFits = (u <= 20)
    End If
End Function

Private Function IsDimName(ByVal toks As Variant) As Boolean
    IsDimName = TokenHit(toks, "saat hour yil year ay month ceyrek quarter hafta week gun day donem period sinif grade kat", "")
End Function

Private Function IsMeasureName(ByVal toks As Variant) As Boolean
    IsMeasureName = TokenHit(toks, "kar yas age boy", "stok mevcut eldeki envanter deger hedef butce kota koli palet emniyet kritik maks ciro gelir satis tutar revenue sales amount profit toplam total adet aded miktar quantity qty gider maliyet cost harcama expense bakiye balance sayi count fiyat price oran rate ratio puan skor score yuzde percent marj margin ortalama avg average mean sicaklik temp derece maas salary sure duration kilo agirlik weight hacim volume stock inventory value target budget quota carton pallet income turnover")
End Function

Private Function IsMeanName(ByVal toks As Variant) As Boolean
    IsMeanName = TokenHit(toks, "yas age boy nps", "fiyat price oran rate ratio puan skor score yuzde percent marj margin ortalama avg average mean sicaklik temp derece maas salary sure duration kilo agirlik weight")
End Function

Private Function SumRank(ByVal nm As String) As Long
    Dim toks As Variant, list As Variant, i As Long
    toks = NameTokens(SplitCamel(nm))
    list = Array("ciro", "gelir", "revenue", "satis", "sales", "tutar", "amount", "kar", "profit", "toplam", "total", "adet", "miktar", "quantity", "qty")
    For i = 0 To UBound(list)
        If list(i) = "kar" Then
            If TokenHit(toks, "kar", "") Then
                SumRank = 30 - i
                Exit Function
            End If
        ElseIf TokenHit(toks, "", CStr(list(i))) Then
            SumRank = 30 - i
            Exit Function
        End If
    Next i
End Function

' ---------- Sütun tipi ve dönüştürme ----------

Private Sub ConvertColumn(ByRef data As Variant, ByVal c As Long, ByVal nRows As Long, ByRef info As ColInfo, ByVal voteComma As Long, ByVal voteDot As Long, ByVal mergeVariants As Boolean, ByVal forceKind As Long)
    Dim r As Long, v As Variant, nP As Long, dateHits As Long, numHits As Long, leadZero As Long
    Dim vc As Long, vd As Long, ambC As Long, ambD As Long, s As String, order As String, vote As String
    Dim decSep As String, toks As Variant, auto As Long, allInt As Boolean, seen As Object, u As Long, nNum As Long
    Dim parsed As Variant, nMin As Double, nMax As Double, lenA As Long, lenOk As Boolean
    Dim kotu As Long, nokta As Long, nKotu As Long, baska As Long, duzey As Long, ilkK As String, ikiK As Boolean, kod As Boolean, orn As String, g As String, tarih As Boolean, gok As Boolean, tek As Long, tekBin As Long, binlik As Boolean
    Dim sk(0 To 11) As Long, sr As String, exC As String, exD As String, sepNot As String, usK As String, usYok As Boolean, usKod As Boolean

    toks = NameTokens(SplitCamel(info.Nm))
    order = DateOrderOf(data, c, nRows)
    For r = 1 To nRows
        v = data(r, c)
        Select Case VarType(v)
            Case vbEmpty
                info.Missing = info.Missing + 1
            Case vbDate
                nP = nP + 1
                dateHits = dateHits + 1
            Case vbDouble
                nP = nP + 1
                numHits = numHits + 1
                If v < 0 Then usYok = True
                If v <> Int(v) Then usYok = True
            Case vbString
                nP = nP + 1
                s = CStr(v)
                tarih = Not IsEmpty(ParseDateText(s, order))
                If tarih Then dateHits = dateHits + 1
                If NumShape(s, g) Then
                    numHits = numHits + 1
                    If Not OnlyDigits(Trim$(s)) Then
                        If Not ExpCode(s) Then
                            usYok = True
                        ElseIf Len(usK) = 0 Then
                            usK = Trim$(s)
                        End If
                    End If
                    If Len(s) > 1 And Left$(s, 1) = "0" And OnlyDigits(s) Then leadZero = leadZero + 1
                    gok = GroupedOk(g)
                    If Not gok Then kotu = kotu + 1
                    If Dotted(s) Then
                        If Not tarih Then
                            nokta = nokta + 1
                            If duzey = 0 Then duzey = CountChar(s, ".")
                            If duzey <> CountChar(s, ".") Then duzey = -1
                            If gok Then
                                If Len(orn) = 0 Then orn = Trim$(s)
                            Else
                                nKotu = nKotu + 1
                                If Len(ilkK) = 0 Then ilkK = s
                                If ilkK <> s Then ikiK = True
                            End If
                        End If
                    ElseIf gok And Not OnlyDigits(Replace(Replace(s, ".", ""), " ", "")) Then
                        baska = baska + 1
                    ElseIf CountChar(s, ".") = 1 And OnlyDigits(Replace(Trim$(s), ".", "")) Then
                        tek = tek + 1
                        If GroupedThree(Trim$(s), ".") Then tekBin = tekBin + 1
                    End If
                    vote = ""
                    If gok Then vote = DecimalVote(s)
                    If gok Then SepTally s, sk
                    If vote = "?," And Len(exC) = 0 Then exC = Trim$(s)
                    If vote = "?." And Len(exD) = 0 Then exD = Trim$(s)
                    If vote = "," Then
                        vc = vc + 1
                    ElseIf vote = "." Then
                        vd = vd + 1
                    ElseIf vote = "?," Then
                        ambC = ambC + 1
                    ElseIf vote = "?." Then
                        ambD = ambD + 1
                    End If
                End If
        End Select
    Next r

    If vc > vd Then
        decSep = ","
    ElseIf vd > vc Then
        decSep = "."
    ElseIf ambD > 0 And ambC = 0 Then
        If voteDot > voteComma Then decSep = "." Else decSep = ","
    ElseIf ambC > 0 And ambD = 0 Then
        If voteComma > voteDot Then decSep = "," Else decSep = "."
    ElseIf voteComma > voteDot Then
        decSep = ","
    Else
        decSep = "."
    End If
    sr = SepRule(sk, decSep, voteComma = voteDot)
    If sr = "C" Then
        decSep = OtherSep(decSep)
        sr = "B"
    End If
    If (sr = "D") = (decSep = ",") Then exD = exC
    If sr = "B" Then
        sepNot = exD & T2(" gibi değerler binlik okundu; ondalık da olabilir. Toplamı raporunla karşılaştır.", " and similar were read with a thousands separator; they may also be decimals. Compare the total with your report.")
    ElseIf sr = "D" Then
        sepNot = exD & T2(" gibi değerler ondalık okundu; binlik de olabilir. Toplamı raporunla karşılaştır.", " and similar were read as decimals; the separator may also mark thousands. Compare the total with your report.")
    End If
    info.Dec = decSep

    ' Noktalı kod sütunu (Hesap, Material: 150.6.19.177): binlik yazımına uymayan noktalı değer varsa ve sütun noktalı yazılardan oluşuyorsa
    ' kod. Tutar sütunundaki tek tük bozuk yazım (1.250.00) sütunu kod yapmaz, okunamadı diye satırıyla yazılır. Web'deki eşi: buildColumn, kod
    ' Başlık kod demiyorsa ve en az 20 noktalı değerin %95'i geçerli binlikse sütun sayıdır: kod sütununda geçersiz yazım çoğunluktadır
    If nKotu > 0 And nokta + tek >= 20 Then binlik = (nokta - nKotu + tekBin) * 100 >= (nokta + tek) * 95
    If binlik Then binlik = Not IsCodeName(toks)
    kod = Not binlik And nKotu > 0 And nokta > baska And (nokta * 2 >= nP Or (ikiK And nokta > nP * 0.05))
    If kod And nKotu <= nP * 0.15 Then kod = Not IsMeasureName(toks)

    If usYok Or numHits < nP * 0.85 Then usK = ""
    ' Adı ölçü diyen sütun (Tutar, Palet) sayı kalır, kod olabileceği söylenir
    If Len(usK) > 0 Then usKod = IsIdName(toks) Or Not IsMeasureName(toks)
    info.Exp = usKod

    If nP = 0 Then
        auto = K_TEXT
    ElseIf dateHits / nP >= 0.85 Then
        auto = K_DATE
    ElseIf kod And numHits / nP >= 0.85 Then
        auto = K_ID
    ElseIf Not usKod And numHits / nP >= 0.85 And kotu * 2 <= numHits Then
        If leadZero / nP > 0.2 Then auto = K_ID Else auto = K_NUM
    Else
        auto = K_CAT
    End If

    If auto = K_NUM Then
        allInt = True
        Set seen = NewMap()
        For r = 1 To nRows
            If Not IsEmpty(data(r, c)) Then
                parsed = ParseNum(data(r, c), decSep)
                If Not IsEmpty(parsed) Then
                    nNum = nNum + 1
                    If CDbl(parsed) <> Int(CDbl(parsed)) Then allInt = False
                    If nNum = 1 Then
                        nMin = CDbl(parsed)
                        nMax = CDbl(parsed)
                        lenA = Len(CStr(Abs(CDbl(parsed))))
                        lenOk = True
                    Else
                        If CDbl(parsed) < nMin Then nMin = CDbl(parsed)
                        If CDbl(parsed) > nMax Then nMax = CDbl(parsed)
                        If Len(CStr(Abs(CDbl(parsed)))) <> lenA Then lenOk = False
                    End If
                    s = CStr(parsed)
                    If MapGet(seen, s) = 0 Then
                        u = u + 1
                        MapSet seen, s, 1
                    End If
                End If
            End If
        Next r
        If (IsIdName(toks) Or IsRefName(toks)) And allInt Then
            auto = K_ID
        ElseIf Not binlik And allInt And nNum >= 5 And lenOk And lenA >= 8 And Not IsMeasureName(toks) Then
            ' Barkod, sicil gibi hep aynı uzunlukta uzun numara: tekrar etse de kimlik
            auto = K_ID
        ElseIf Not binlik And allInt And u = nNum And nNum > 20 And Not IsMeasureName(toks) And (nMax - nMin + 1 <= 3 * u Or (lenOk And lenA >= 7)) Then
            ' Değerden: sıralı/yoğun numara ya da hep aynı uzunlukta uzun numara ise kimlik
            auto = K_ID
        ElseIf allInt And IsDimName(toks) And Not IsMeasureName(toks) And DimFits(toks, nMin, nMax, u) Then
            auto = K_CAT
            info.Ordered = True
        ElseIf allInt And u <= 6 And nNum >= u * 3 And Not IsMeasureName(toks) And MonthIndex(info.Nm) = 0 Then
            auto = K_CAT
            info.Ordered = True
        End If
    End If

    ' Hepsi geçerli binlik ama hepsi aynı sayıda noktalı (150.100.200): kod da olabilir; karar tür seçiminin yanında yazar
    If forceKind = 0 And nP > 1 And Len(orn) > 0 And (auto = K_NUM Or auto = K_ID Or (auto = K_CAT And info.Ordered)) Then
        If (kod And nokta > 2 * nKotu) Or (Not kod And nokta > nKotu And nokta = nP And duzey > 1) Then
            If Not (IsMeasureName(toks) Or IsIdName(toks) Or IsRefName(toks)) Then
                If auto = K_NUM Then
                    info.KodNot = orn & T2(" gibi değerler sayı okundu. Kodsa Kimlik seç.", " and similar were read as numbers. If they are codes, choose Kimlik.")
                Else
                    info.KodNot = orn & T2(" gibi değerler kod okundu. Sayıysa Sayı seç.", " and similar were read as codes. If they are numbers, choose Sayı.")
                End If
                info.KodSor = (auto = K_ID And Not IsCodeName(toks))
            End If
        End If
    End If
    If forceKind = 0 And Len(usK) > 0 And (usKod Or auto = K_NUM) And Not (IsIdName(toks) Or IsRefName(toks)) Then
        If auto = K_NUM Then
            info.KodNot = usK & T2(" gibi değerler sayı okundu. Kodsa Kimlik seç.", " and similar were read as numbers. If they are codes, choose Kimlik.")
        Else
            info.KodNot = usK & T2(" gibi değerler kod okundu. Sayıysa Sayı seç.", " and similar were read as codes. If they are numbers, choose Sayı.")
        End If
        info.KodSor = (auto <> K_NUM And Not IsCodeName(toks))
    End If
    info.AutoKind = auto
    If forceKind > 0 Then info.Kind = forceKind Else info.Kind = auto
    If Len(info.KodNot) = 0 And info.Kind = K_NUM And Len(sepNot) > 0 Then
        info.KodNot = sepNot
        info.SepSor = True
    End If

    Select Case info.Kind
        Case K_NUM
            ConvertNumber data, c, nRows, info, decSep, toks
        Case K_DATE
            ConvertDate data, c, nRows, info, order
        Case K_CAT
            If info.Ordered And numHits = nP Then
                For r = 1 To nRows
                    If Not IsEmpty(data(r, c)) Then data(r, c) = ParseNum(data(r, c), decSep)
                Next r
                info.Uniq = u
            Else
                ConvertText data, c, nRows, info, mergeVariants
                If forceKind = 0 Then
                    ' Çok farklı değer varsa kategori değil serbest metindir
                    If nP > 0 Then
                        If (info.Uniq > 50 And info.Uniq / nP > 0.5) Or (info.Uniq = nP And nP > 20) Then
                            ' 10E4 kodu A-1 gibi işlenir: az değerliyse kırılım, çok değerliyse kimlik
                            If IsIdName(toks) Or usKod Then info.Kind = K_ID Else info.Kind = K_TEXT
                            info.AutoKind = info.Kind
                        End If
                    End If
                End If
            End If
        Case Else
            ConvertText data, c, nRows, info, False
    End Select
End Sub

Private Sub ConvertNumber(ByRef data As Variant, ByVal c As Long, ByVal nRows As Long, ByRef info As ColInfo, ByVal decSep As String, ByVal toks As Variant)
    Dim r As Long, p As Variant, seen As Object, s As String, allUnit As Boolean, n As Long, between01 As Boolean, anyFrac As Boolean, x As Double
    info.Unit = DetectUnit(data, c, nRows)
    Set seen = NewMap()
    between01 = True
    For r = 1 To nRows
        If Not IsEmpty(data(r, c)) Then
            p = ParseNum(data(r, c), decSep)
            If IsEmpty(p) Then
                info.Invalid = info.Invalid + 1
                If info.Invalid <= 5 Then info.BadAt = info.BadAt & "," & r
                data(r, c) = Empty
            Else
                x = CDbl(p)
                data(r, c) = x
                If n = 0 Then
                    info.MinV = x
                    info.MaxV = x
                Else
                    If x < info.MinV Then info.MinV = x
                    If x > info.MaxV Then info.MaxV = x
                End If
                n = n + 1
                If x < 0 Or x > 1 Then between01 = False
                If x > 0 And x < 1 Then anyFrac = True
                s = CStr(x)
                If MapGet(seen, s) = 0 Then
                    info.Uniq = info.Uniq + 1
                    MapSet seen, s, 1
                End If
            End If
        End If
    Next r
    info.AggSum = Not (IsMeanName(toks) Or info.Unit = "%" Or (between01 And anyFrac))
End Sub

Private Sub ConvertDate(ByRef data As Variant, ByVal c As Long, ByVal nRows As Long, ByRef info As ColInfo, ByVal order As String)
    Dim r As Long, v As Variant, p As Variant, x As Double, seen As Object, s As String, n As Long
    Set seen = NewMap()
    For r = 1 To nRows
        v = data(r, c)
        If Not IsEmpty(v) Then
            p = Empty
            If VarType(v) = vbDate Then
                p = CDbl(CDate(v))
            ElseIf VarType(v) = vbString Then
                p = ParseDateText(CStr(v), order)
            End If
            If IsEmpty(p) Then
                info.Invalid = info.Invalid + 1
                data(r, c) = Empty
            Else
                x = Int(CDbl(p))
                data(r, c) = x
                If n = 0 Then
                    info.MinV = x
                    info.MaxV = x
                Else
                    If x < info.MinV Then info.MinV = x
                    If x > info.MaxV Then info.MaxV = x
                End If
                n = n + 1
                s = CStr(x)
                If MapGet(seen, s) = 0 Then
                    info.Uniq = info.Uniq + 1
                    MapSet seen, s, 1
                End If
            End If
        End If
    Next r
End Sub

Private Function HasMixedCase(ByVal s As String) As Boolean
    HasMixedCase = (s <> UCase$(s)) And (s <> LCase$(s))
End Function

Private Function TurkishScore(ByVal s As String) As Long
    Dim codes As Variant, i As Long
    codes = Array(231, 287, 305, 246, 351, 252, 199, 286, 214, 350, 220)
    For i = 0 To UBound(codes)
        If InStr(s, ChrW$(codes(i))) > 0 Then TurkishScore = TurkishScore + 1
    Next i
    If InStr(s, ChrW$(304)) > 0 And HasMixedCase(s) Then TurkishScore = TurkishScore + 1
End Function

Private Function KeyOf(ByVal s As String) As String
    ' Yazım karşılaştırma anahtarı: Türkçe katlama ve kenar noktalama temizliği
    Dim f As String
    f = Fold(s)
    Do While Len(f) > 1 And InStr(".,;:-_'""!?()", Left$(f, 1)) > 0
        f = Mid$(f, 2)
    Loop
    Do While Len(f) > 1 And InStr(".,;:-_'""!?()", Right$(f, 1)) > 0
        f = Left$(f, Len(f) - 1)
    Loop
    KeyOf = f
End Function

Private Sub ConvertText(ByRef data As Variant, ByVal c As Long, ByVal nRows As Long, ByRef info As ColInfo, ByVal mergeVariants As Boolean)
    Dim r As Long, s As String, k As String, keyMap As Object, varMap As Object, nKeys As Long, nVar As Long
    Dim keyIdx As Long, varIdx As Long, vKey() As Long, vStr() As String, vCnt() As Long, best() As Long, varCount() As Long
    Dim i As Long, b As Long, better As Boolean, rowKey() As Long, vk As String
    ReDim vKey(1 To 64)
    ReDim vStr(1 To 64)
    ReDim vCnt(1 To 64)
    ReDim rowKey(1 To nRows)
    Set keyMap = NewMap()
    Set varMap = NewMap()
    For r = 1 To nRows
        If Not IsEmpty(data(r, c)) Then
            If VarType(data(r, c)) = vbDate Then
                s = DateIso(CDbl(CDate(data(r, c))))
            ElseIf VarType(data(r, c)) = vbDouble Then
                s = NumToPlain(CDbl(data(r, c)))
            Else
                s = CStr(data(r, c))
            End If
            data(r, c) = s
            k = KeyOf(s)
            keyIdx = MapGet(keyMap, k)
            If keyIdx = 0 Then
                nKeys = nKeys + 1
                keyIdx = nKeys
                MapSet keyMap, k, keyIdx
            End If
            rowKey(r) = keyIdx
            If Not mColl Then vk = s Else vk = CaseCode(s)
            varIdx = MapGet(varMap, vk)
            If varIdx = 0 Then
                nVar = nVar + 1
                If nVar > UBound(vKey) Then
                    ReDim Preserve vKey(1 To nVar * 2)
                    ReDim Preserve vStr(1 To nVar * 2)
                    ReDim Preserve vCnt(1 To nVar * 2)
                End If
                varIdx = nVar
                vKey(nVar) = keyIdx
                vStr(nVar) = s
                MapSet varMap, vk, nVar
            End If
            vCnt(varIdx) = vCnt(varIdx) + 1
        End If
    Next r
    If nKeys = 0 Then Exit Sub
    If Not mergeVariants Then
        info.Uniq = nVar
        Exit Sub
    End If
    ReDim best(1 To nKeys)
    ReDim varCount(1 To nKeys)
    For i = 1 To nVar
        keyIdx = vKey(i)
        varCount(keyIdx) = varCount(keyIdx) + 1
        b = best(keyIdx)
        If b = 0 Then
            best(keyIdx) = i
        Else
            better = False
            If HasMixedCase(vStr(i)) <> HasMixedCase(vStr(b)) Then
                better = HasMixedCase(vStr(i))
            ElseIf TurkishScore(vStr(i)) <> TurkishScore(vStr(b)) Then
                better = TurkishScore(vStr(i)) > TurkishScore(vStr(b))
            Else
                better = vCnt(i) > vCnt(b)
            End If
            If better Then best(keyIdx) = i
        End If
    Next i
    For i = 1 To nKeys
        If varCount(i) > 1 Then info.MergedKeys = info.MergedKeys + 1
    Next i
    For r = 1 To nRows
        If rowKey(r) > 0 Then data(r, c) = vStr(best(rowKey(r)))
    Next r
    info.Uniq = nKeys
End Sub

Private Function CaseCode(ByVal s As String) As String
    ' Collection büyük/küçük harfe duyarsız olduğu için harf düzenini de anahtara katar
    Dim i As Long, r As String, ch As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch <> LCase$(ch) Then r = r & "1" Else r = r & "0"
    Next i
    CaseCode = s & Chr$(1) & r
End Function

Private Function NumToPlain(ByVal x As Double) As String
    NumToPlain = Replace(CStr(x), ",", ".")
End Function

Private Function DateIso(ByVal x As Double) As String
    DateIso = Year(x) & "-" & Right$("0" & Month(x), 2) & "-" & Right$("0" & Day(x), 2)
End Function

' ---------- Tablo şekli ----------

Private Function IsTextHeaderCell(ByVal v As Variant) As Boolean
    Dim s As String, k As String
    If VarType(v) <> vbString Then Exit Function
    s = CStr(v)
    If Len(s) = 0 Then Exit Function
    If NumShape(s, k) Then Exit Function
    If Not IsEmpty(ParseDateText(s, "dmy")) Then Exit Function
    IsTextHeaderCell = True
End Function

Private Function CellFilled(ByVal v As Variant) As Boolean
    If IsError(v) Then Exit Function
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbString Then
        CellFilled = Len(CleanSpaces(CStr(v))) > 0
    Else
        CellFilled = True
    End If
End Function

' Başlık satırını bulur. 0 dönerse başlık yoktur veya sayfa boştur.
Public Function FindHeaderRow(ByRef arr As Variant) As Long
    Dim nR As Long, nC As Long, r As Long, c As Long, filled As Long, widest As Long, txt As Long, lim As Long
    nR = UBound(arr, 1)
    nC = UBound(arr, 2)
    lim = nR
    If lim > 50 Then lim = 50
    For r = 1 To lim
        filled = 0
        For c = 1 To nC
            If CellFilled(arr(r, c)) Then filled = filled + 1
        Next c
        If filled > widest Then widest = filled
    Next r
    If widest = 0 Then Exit Function
    lim = nR
    If lim > 15 Then lim = 15
    For r = 1 To lim
        filled = 0
        txt = 0
        For c = 1 To nC
            If CellFilled(arr(r, c)) Then
                filled = filled + 1
                If Not IsError(arr(r, c)) Then
                    If IsTextHeaderCell(CleanSpaces(CStr(arr(r, c)))) And VarType(arr(r, c)) = vbString Then txt = txt + 1
                End If
            End If
        Next c
        If filled >= widest * 0.6 And filled > 0 And txt >= filled * 0.7 Then
            FindHeaderRow = r
            Exit Function
        End If
    Next r
End Function

Private Function IsTotalRow(ByRef arr As Variant, ByVal r As Long, ByVal nC As Long) As Boolean
    Dim c As Long, seenText As Long, f As String
    For c = 1 To nC
        If VarType(arr(r, c)) = vbString Then
            f = Fold(CStr(arr(r, c)))
            If Len(f) > 0 Then
                seenText = seenText + 1
                If f = "toplam" Or f = "genel toplam" Or f = "ara toplam" Or f = "total" Or f = "grand total" Or f = "subtotal" Or f = "sub total" Or f = "sum" Then
                    IsTotalRow = True
                    Exit Function
                End If
                If seenText >= 3 Then Exit Function
            End If
        End If
    Next c
End Function

' Sütun adlarını başlık satırından okur; boşsa "Sutun N" verir.
Private Function HeaderName(ByRef arr As Variant, ByVal hdr As Long, ByVal c As Long) As String
    Dim s As String
    If hdr > 0 Then
        If Not IsError(arr(hdr, c)) Then s = CleanSpaces(CStr(arr(hdr, c)))
    End If
    If Len(s) = 0 Then s = T2("Sütun ", "Column ") & c
    HeaderName = s
End Function

' ---------- Birleştirme (Excel'e dokunmayan saf hesap) ----------

' srcs(i): 2B dizi, hdrs(i): başlık satırı (0 = başlıksız)
Public Sub CombineSources(ByRef srcs As Variant, ByRef hdrs As Variant, ByRef files As Variant, ByRef sheetsIn As Variant, ByVal nSrc As Long, _
    ByVal dropTotals As Boolean, ByRef outData As Variant, ByRef names() As String, ByRef nRows As Long, ByRef nCols As Long, ByRef statRead() As Long, ByRef statTotals() As Long)

    Dim i As Long, r As Long, c As Long, nameMap As Object, arr As Variant, k As String, idx As Long, hdr As Long
    Dim nR As Long, nC As Long, total As Long, mapCols() As Variant, m As Variant, anyVal As Boolean, keep() As Variant, flags As Variant, sumCols As Long
    Dim seenNames As Object, baseName As String, n As Long

    For i = 1 To nSrc
        sumCols = sumCols + UBound(srcs(i), 2)
    Next i
    ReDim names(1 To sumCols + 1)
    ReDim statRead(1 To nSrc)
    ReDim statTotals(1 To nSrc)
    ReDim mapCols(1 To nSrc)
    ReDim keep(1 To nSrc)
    Set nameMap = NewMap()
    nCols = 0

    For i = 1 To nSrc
        arr = srcs(i)
        nC = UBound(arr, 2)
        hdr = hdrs(i)
        m = NewLongArray(nC)
        For c = 1 To nC
            If hdr > 0 Then
                If CellFilled(arr(hdr, c)) Then
                    k = Fold(HeaderName(arr, hdr, c))
                Else
                    k = ""
                End If
            Else
                k = Fold(T2("Sütun ", "Column ") & c)
            End If
            If Len(k) = 0 Then
                If ColumnHasData(arr, hdr, c) Then k = Fold(T2("Sütun ", "Column ") & c)
            End If
            If Len(k) > 0 Then
                ' Aynı dosyada aynı adlı iki sütun varsa ikincisi ayrı tutulur
                baseName = k
                n = 1
                Do While ColumnKeyTaken(m, c, nameMap, k)
                    n = n + 1
                    k = baseName & " (" & n & ")"
                Loop
                idx = MapGet(nameMap, k)
                If idx = 0 Then
                    nCols = nCols + 1
                    idx = nCols
                    MapSet nameMap, k, idx
                    names(nCols) = HeaderName(arr, hdr, c)
                    If n > 1 Then names(nCols) = names(nCols) & " (" & n & ")"
                End If
                m(c) = idx
            End If
        Next c
        mapCols(i) = m

        nR = UBound(arr, 1)
        flags = NewLongArray(nR)
        For r = hdr + 1 To nR
            anyVal = False
            For c = 1 To nC
                If m(c) > 0 Then
                    If Not IsEmpty(NormCell(arr(r, c))) Then
                        anyVal = True
                        Exit For
                    End If
                End If
            Next c
            If anyVal Then
                If IsTotalRow(arr, r, nC) Then
                    statTotals(i) = statTotals(i) + 1
                    If Not dropTotals Then flags(r) = 1
                Else
                    flags(r) = 1
                End If
                If flags(r) = 1 Then
                    statRead(i) = statRead(i) + 1
                    total = total + 1
                End If
            End If
        Next r
        keep(i) = flags
    Next i

    nRows = total
    If total = 0 Then Exit Sub
    ReDim outData(1 To total, 1 To nCols + 2)
    ReDim mSrcRow(1 To total)
    ReDim mSrcNo(1 To total)
    Dim o As Long, fl As Variant, mm As Variant
    For i = 1 To nSrc
        arr = srcs(i)
        fl = keep(i)
        mm = mapCols(i)
        nR = UBound(arr, 1)
        nC = UBound(arr, 2)
        For r = hdrs(i) + 1 To nR
            If fl(r) = 1 Then
                o = o + 1
                mSrcRow(o) = r
                mSrcNo(o) = i
                For c = 1 To nC
                    If mm(c) > 0 Then outData(o, mm(c)) = NormCell(arr(r, c))
                Next c
                outData(o, nCols + 1) = files(i)
                outData(o, nCols + 2) = sheetsIn(i)
            End If
        Next r
    Next i
End Sub

Private Function NewLongArray(ByVal n As Long) As Variant
    ' Her çağrı ayrı bir dizi üretir
    Dim a() As Long
    ReDim a(1 To n)
    NewLongArray = a
End Function

Private Function ColumnHasData(ByRef arr As Variant, ByVal hdr As Long, ByVal c As Long) As Boolean
    Dim r As Long
    For r = hdr + 1 To UBound(arr, 1)
        If CellFilled(arr(r, c)) Then
            ColumnHasData = True
            Exit Function
        End If
    Next r
End Function

Private Function ColumnKeyTaken(ByRef m As Variant, ByVal c As Long, ByVal nameMap As Object, ByVal k As String) As Boolean
    Dim j As Long, idx As Long
    idx = MapGet(nameMap, k)
    If idx = 0 Then Exit Function
    For j = 1 To c - 1
        If m(j) = idx Then
            ColumnKeyTaken = True
            Exit Function
        End If
    Next j
End Function

Private Sub GroupVotes(ByRef data As Variant, ByVal nRows As Long, ByVal nCols As Long, ByRef voteComma As Long, ByRef voteDot As Long)
    Dim r As Long, c As Long, lim As Long, s As String, vote As String
    lim = nRows
    If lim > 2000 Then lim = 2000
    For c = 1 To nCols
        For r = 1 To lim
            If VarType(data(r, c)) = vbString Then
                s = CStr(data(r, c))
                If LooksNumeric(s) Then
                    vote = DecimalVote(s)
                    If vote = "," Then
                        voteComma = voteComma + 1
                    ElseIf vote = "." Then
                        voteDot = voteDot + 1
                    End If
                End If
            End If
        Next r
    Next c
End Sub

' Filtre: fCols sütun no, fConds katlanmış koşul, fV1/fV2 ham değerler
Private Function RowPasses(ByRef data As Variant, ByVal r As Long, ByRef infos() As ColInfo, ByVal nF As Long, ByRef fCols() As Long, ByRef fConds() As String, ByRef fV1 As Variant, ByRef fV2 As Variant) As Boolean
    Dim i As Long, c As Long, v As Variant
    RowPasses = True
    For i = 1 To nF
        c = fCols(i)
        v = data(r, c)
        If Not CondHolds(v, infos(c).Kind, fConds(i), fV1(i), fV2(i)) Then
            RowPasses = False
            Exit Function
        End If
    Next i
End Function

Public Function FilterNumber(ByVal v As Variant, ByVal kind As Long) As Variant
    ' Filtrede yazılan değeri sütunun türüne çevirir
    FilterNumber = Empty
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        FilterNumber = CDbl(CDate(v))
    ElseIf VarType(v) = vbString Then
        If kind = K_DATE Then
            FilterNumber = ParseDateText(CStr(v), TypedOrder(CStr(v)))
        Else
            FilterNumber = ParseNum(CStr(v), TextDec(CStr(v)))
        End If
    ElseIf IsNumeric(v) Then
        FilterNumber = CDbl(v)
    End If
End Function

' Excel sayıları 15 anlamlı haneyle karşılaştırır, VBA ham kayan noktayla: hesaplanmış 4387,0199999999995 ile yazılan 4387,02 aynı tutardır.
' İki yanı tam sayı olan çift olduğu gibi kalır: 16 haneli iki kod eşit sayılmaz (web'deki eşi: same15)
Public Function Same15(ByVal x As Double, ByVal y As Double) As Boolean
    Dim m As Double
    If x = y Then
        Same15 = True
        Exit Function
    End If
    m = Abs(x)
    If Abs(y) > m Then m = Abs(y)
    If Abs(x - y) > 0.00000000000001 * m Then Exit Function
    If x = Int(x) And y = Int(y) Then Exit Function
    Same15 = (Format$(x, "0.00000000000000E+00") = Format$(y, "0.00000000000000E+00"))
End Function

Public Function CondHolds(ByVal v As Variant, ByVal kind As Long, ByVal cond As String, ByVal a As Variant, ByVal b As Variant) As Boolean
    Dim isNum As Boolean, x As Double, na As Variant, nb As Variant, sv As String, parts As Variant, i As Long
    If IsEmpty(v) Then
        CondHolds = (cond = "esit degil")
        Exit Function
    End If
    isNum = (kind = K_NUM Or kind = K_DATE) And VarType(v) = vbDouble
    If isNum Then
        x = CDbl(v)
        na = FilterNumber(a, kind)
        nb = FilterNumber(b, kind)
    Else
        If VarType(v) = vbDouble Then sv = Fold(NumToPlain(CDbl(v))) Else sv = Fold(CStr(v))
    End If
    Select Case cond
        Case "esittir", "esit degil"
            Dim hit As Boolean
            If isNum And VarType(a) <> vbString Then
                If Not IsEmpty(na) Then hit = Same15(x, CDbl(na))
                If cond = "esittir" Then CondHolds = hit Else CondHolds = Not hit
                Exit Function
            End If
            parts = Split(CStr(a), ";")
            For i = LBound(parts) To UBound(parts)
                If isNum Then
                    Dim np As Variant
                    np = FilterNumber(CleanSpaces(CStr(parts(i))), kind)
                    If Not IsEmpty(np) Then
                        If Same15(x, CDbl(np)) Then hit = True
                    End If
                ElseIf sv = Fold(CStr(parts(i))) Then
                    hit = True
                End If
            Next i
            If cond = "esittir" Then CondHolds = hit Else CondHolds = Not hit
        Case "icerir"
            If isNum Then
                CondHolds = InStr(NumToPlain(x), CStr(a)) > 0
            Else
                CondHolds = InStr(sv, Fold(CStr(a))) > 0
            End If
        Case "buyuktur"
            If isNum And Not IsEmpty(na) Then CondHolds = (x > CDbl(na) And Not Same15(x, CDbl(na)))
        Case "kucuktur"
            If isNum And Not IsEmpty(na) Then CondHolds = (x < CDbl(na) And Not Same15(x, CDbl(na)))
        Case "arasinda"
            If isNum And Not IsEmpty(na) And Not IsEmpty(nb) Then CondHolds = ((x >= CDbl(na) Or Same15(x, CDbl(na))) And (x <= CDbl(nb) Or Same15(x, CDbl(nb))))
        Case Else
            CondHolds = True
    End Select
End Function

Private Function RowKey(ByRef data As Variant, ByVal r As Long, ByVal nCols As Long) As String
    Dim c As Long, s As String
    For c = 1 To nCols
        If Not IsEmpty(data(r, c)) Then s = s & CStr(data(r, c))
        s = s & Chr$(31)
    Next c
    RowKey = s
End Function

' Dönem etiketi: tarih aralığına göre gün, ay, çeyrek veya yıl
Public Function PeriodLabel(ByVal x As Double, ByVal grain As String) As String
    Select Case grain
        Case "day"
            PeriodLabel = DateIso(x)
        Case "month"
            PeriodLabel = Year(x) & "-" & Right$("0" & Month(x), 2)
        Case "quarter"
            PeriodLabel = Year(x) & " Ç" & (Int((Month(x) - 1) / 3) + 1)
        Case Else
            PeriodLabel = CStr(Year(x))
    End Select
End Function

Public Function GrainFor(ByVal minV As Double, ByVal maxV As Double) As String
    Dim span As Double
    span = maxV - minV
    If span <= 62 Then
        GrainFor = "day"
    ElseIf span <= 1200 Then
        GrainFor = "month"
    ElseIf span <= 3000 Then
        GrainFor = "quarter"
    Else
        GrainFor = "year"
    End If
End Function

' ---------- Excel durumu ----------

Private Sub BeginWork()
    mBusy = True
    mWasScreen = Application.ScreenUpdating
    mWasEvents = Application.EnableEvents
    mWasAlerts = Application.DisplayAlerts
    On Error Resume Next
    mWasCalc = Application.Calculation
    mWasSec = Application.AutomationSecurity
    Application.ScreenUpdating = False
    Application.EnableEvents = False
    Application.DisplayAlerts = False
    Application.Calculation = -4135
    Application.AutomationSecurity = 3
    On Error GoTo 0
End Sub

Private Sub EndWork()
    On Error Resume Next
    Application.Calculation = mWasCalc
    Application.AutomationSecurity = mWasSec
    Application.ScreenUpdating = mWasScreen
    Application.EnableEvents = mWasEvents
    Application.DisplayAlerts = mWasAlerts
    Application.StatusBar = False
    mBusy = False
    On Error GoTo 0
End Sub

Private Sub Progress(ByVal msg As String)
    On Error Resume Next
    Application.StatusBar = "Otopano: " & msg
    DoEvents
    On Error GoTo 0
End Sub

Private Function LastRowOf(ByVal ws As Object, ByVal col As Long) As Long
    Dim r As Long
    r = ws.UsedRange.Row + ws.UsedRange.Rows.Count - 1
    Do While r > 1
        If Len(CStr(ws.Cells(r, col).Value)) > 0 Then Exit Do
        r = r - 1
    Loop
    LastRowOf = r
End Function

Private Function FileNameOf(ByVal path As String) As String
    Dim p As Long
    p = InStrRev(path, "\")
    If InStrRev(path, "/") > p Then p = InStrRev(path, "/")
    FileNameOf = Mid$(path, p + 1)
End Function

Private Function SheetByName(ByVal wb As Object, ByVal nm As String) As Object
    Dim ws As Object
    For Each ws In wb.Worksheets
        If StrComp(ws.Name, nm, vbTextCompare) = 0 Then
            Set SheetByName = ws
            Exit Function
        End If
    Next ws
End Function

Private Function ExistingBook(ByVal path As String) As Object
    Dim wb As Object
    For Each wb In Application.Workbooks
        If StrComp(wb.FullName, path, vbTextCompare) = 0 Or StrComp(wb.Name, path, vbTextCompare) = 0 Then
            Set ExistingBook = wb
            Exit Function
        End If
    Next wb
End Function

Private Function IsTextFile(ByVal path As String) As Boolean
    Dim e As String
    e = LCase$(Mid$(path, InStrRev(path, ".") + 1))
    IsTextFile = (e = "csv" Or e = "txt" Or e = "tsv")
End Function

' Metin dosyasını yeni, tek sayfalı bir kitaba yazı olarak koyar. Okunamayan dosyada Nothing; sığmayanda errMsg dolar
Private Function MetinKitap(ByVal path As String, ByRef errMsg As String) As Object
    Dim a As Variant, wb As Object, s As String, nm As String
    On Error GoTo Son
    If Not MetinOku(path, s) Then Exit Function
    a = MetinAyir(s)
    If IsArray(a) Then
        If UBound(a, 1) > MAX_ROWS Or UBound(a, 2) > 16384 Then
            errMsg = T2("Dosya bir Excel sayfasına sığmıyor.", "The file does not fit on one Excel sheet.")
            Exit Function
        End If
    End If
    Set wb = Application.Workbooks.Add(-4167)
    nm = FileNameOf(path)
    If InStrRev(nm, ".") > 1 Then nm = Left$(nm, InStrRev(nm, ".") - 1)
    On Error Resume Next
    wb.Worksheets(1).Name = Left$(CleanSheetName(nm), 31)
    Err.Clear
    On Error GoTo Son
    If IsArray(a) Then wb.Worksheets(1).Range(wb.Worksheets(1).Cells(1, 1), wb.Worksheets(1).Cells(UBound(a, 1), UBound(a, 2))).Value = KeepText(a)
    Set MetinKitap = wb
    Exit Function
Son:
    Err.Clear
    On Error Resume Next
    If Not wb Is Nothing Then wb.Close SaveChanges:=False
End Function

' Dosyanın yazısı. Kodlama: UTF-8 (imzalı ya da imzasız), UTF-16 (imzalı), değilse Windows-1254
Private Function MetinOku(ByVal path As String, ByRef s As String) As Boolean
    Dim f As Integer, n As Long, b() As Byte, i As Long, k As Long, c As Long, u As Long, j As Long, utf As Boolean, h As Variant
    On Error GoTo Son
    s = ""
    If Len(Dir$(path)) = 0 Then Exit Function
    f = FreeFile
    Open path For Binary Access Read As #f
    n = LOF(f)
    If n > 0 Then
        ReDim b(0 To n - 1)
        Get #f, 1, b
    End If
    Close #f
    f = 0
    MetinOku = True
    If n = 0 Then Exit Function
    s = Space$(n)
    If n >= 2 Then
        If (b(0) = 255 And b(1) = 254) Or (b(0) = 254 And b(1) = 255) Then
            j = IIf(b(0) = 255, 0, 1)
            For i = 2 To n - 2 Step 2
                k = k + 1
                Mid$(s, k, 1) = ChrW$(Kisa(CLng(b(i + 1 - j)) * 256 + b(i + j)))
            Next i
            s = Left$(s, k)
            Exit Function
        End If
    End If
    ' Bütün dosya geçerli UTF-8 mi
    utf = True
    i = 0
    Do While i < n
        If b(i) >= 128 Then
            If b(i) >= 194 And b(i) <= 223 Then
                u = 1
            ElseIf b(i) >= 224 And b(i) <= 239 Then
                u = 2
            ElseIf b(i) >= 240 And b(i) <= 244 Then
                u = 3
            Else
                u = 9
            End If
            If i + u >= n Then
                utf = False
                Exit Do
            End If
            For j = 1 To u
                If b(i + j) < 128 Or b(i + j) > 191 Then utf = False
            Next j
            If Not utf Then Exit Do
            i = i + u
        End If
        i = i + 1
    Loop
    i = 0
    If utf Then
        If n >= 3 Then
            If b(0) = 239 And b(1) = 187 And b(2) = 191 Then i = 3
        End If
        Do While i < n
            c = b(i)
            If c < 128 Then
                i = i + 1
            ElseIf c < 224 Then
                c = (c And 31) * 64 + (b(i + 1) And 63)
                i = i + 2
            ElseIf c < 240 Then
                c = (c And 15) * 4096 + (b(i + 1) And 63) * 64& + (b(i + 2) And 63)
                i = i + 3
            Else
                c = (c And 7) * 262144 + (b(i + 1) And 63) * 4096& + (b(i + 2) And 63) * 64& + (b(i + 3) And 63) - 65536
                k = k + 1
                Mid$(s, k, 1) = ChrW$(Kisa(55296 + c \ 1024))
                c = 56320 + c Mod 1024
                i = i + 4
            End If
            k = k + 1
            Mid$(s, k, 1) = ChrW$(Kisa(c))
        Loop
        s = Left$(s, k)
    Else
        ' Windows-1254: 128-159 arası ve altı Türkçe harf dışında Latin-1 ile aynı
        h = Array(8364, 129, 8218, 402, 8222, 8230, 8224, 8225, 710, 8240, 352, 8249, 338, 141, 142, 143, 144, 8216, 8217, 8220, 8221, 8226, 8211, 8212, 732, 8482, 353, 8250, 339, 157, 158, 376)
        For i = 0 To n - 1
            c = b(i)
            Select Case c
                Case 128 To 159: c = h(c - 128)
                Case 208: c = 286
                Case 221: c = 304
                Case 222: c = 350
                Case 240: c = 287
                Case 253: c = 305
                Case 254: c = 351
            End Select
            Mid$(s, i + 1, 1) = ChrW$(c)
        Next i
    End If
    Exit Function
Son:
    MetinOku = False
    Err.Clear
    If f > 0 Then Close #f
End Function
' ChrW işaretli 16 bit alır
Private Function Kisa(ByVal c As Long) As Long
    Kisa = IIf(c > 32767, c - 65536, c)
End Function

' Yazıyı satır ve sütunlara ayırır: ayraç sekme, ; ya da , ; tırnak içinde ayraç, satır sonu ve "" olabilir. Kapanmayan tırnak varsa tırnaklar düz harf sayılır
Private Function MetinAyir(ByVal s As String) As Variant
    Dim d As String, a() As Variant, nC As Long, i As Long, k As Long, c As Long, r As Long, ilk As Long
    ilk = 1
    ' Excel'in "sep=;" satırı
    If LCase$(Left$(s, 4)) = "sep=" And Len(s) >= 5 Then
        d = Mid$(s, 5, 1)
        i = InStr(s, vbLf)
        If i = 0 Then i = InStr(s, vbCr)
        If i = 0 Then Exit Function
        ilk = i + 1
    Else
        d = MetinAyrac(s)
    End If
    If Not MetinTara(s, ilk, d, True) Then MetinTara s, ilk, d, False
    If mMtR = 0 Then Exit Function
    For r = 1 To mMtR
        If r < mMtR Then c = mMtS(r + 1) - mMtS(r) Else c = mMtF + 1 - mMtS(r)
        If c > nC Then nC = c
    Next r
    ReDim a(1 To mMtR, 1 To nC)
    For r = 1 To mMtR
        If r < mMtR Then k = mMtS(r + 1) - 1 Else k = mMtF
        For i = mMtS(r) To k
            If Len(mMtV(i)) > 0 Then a(r, i - mMtS(r) + 1) = Left$(mMtV(i), 32767)
        Next i
    Next r
    MetinAyir = a
End Function

Private Function MetinAyrac(ByRef s As String) As String
    Dim i As Long, n As Long, cS As Long, cV As Long, cT As Long, q As Boolean
    n = Len(s)
    If n > 262144 Then n = 262144
    For i = 1 To n
        Select Case Mid$(s, i, 1)
            Case """": q = Not q
            Case ";": If Not q Then cS = cS + 1
            Case ",": If Not q Then cV = cV + 1
            Case vbTab: If Not q Then cT = cT + 1
        End Select
    Next i
    If cT > cS And cT > cV Then
        MetinAyrac = vbTab
    ElseIf cS > 0 And cS >= cV Then
        MetinAyrac = ";"
    Else
        MetinAyrac = ","
    End If
End Function

' mMtV: alanlar, mMtS(r): r. satırın ilk alanı. Tırnak kapanmadan dosya biterse False
Private Function MetinTara(ByRef s As String, ByVal ilk As Long, ByVal d As String, ByVal tirnak As Boolean) As Boolean
    Dim i As Long, n As Long, bas As Long, ch As String, t As String, son As Boolean
    n = Len(s)
    mMtF = 0
    mMtR = 0
    ReDim mMtV(1 To 256)
    ReDim mMtS(1 To 64)
    i = ilk
    MetinTara = True
    Do While i <= n
        mMtR = mMtR + 1
        If mMtR > UBound(mMtS) Then
            ReDim Preserve mMtS(1 To 2 * mMtR)
        End If
        mMtS(mMtR) = mMtF + 1
        son = False
        Do
            t = ""
            If tirnak And Mid$(s, i, 1) = """" Then
                i = i + 1
                Do
                    bas = InStr(i, s, """")
                    If bas = 0 Then
                        MetinTara = False
                        Exit Function
                    End If
                    t = t & Mid$(s, i, bas - i)
                    i = bas + 1
                    If Mid$(s, i, 1) <> """" Then Exit Do
                    t = t & """"
                    i = i + 1
                Loop
            End If
            bas = i
            Do While i <= n
                ch = Mid$(s, i, 1)
                If ch = d Or ch = vbCr Or ch = vbLf Then Exit Do
                i = i + 1
            Loop
            mMtF = mMtF + 1
            If mMtF > UBound(mMtV) Then
                ReDim Preserve mMtV(1 To 2 * mMtF)
            End If
            mMtV(mMtF) = Replace(t & Mid$(s, bas, i - bas), vbCrLf, vbLf)
            If i > n Then Exit Do
            If ch = d Then
                i = i + 1
                If i > n Then
                    ' Satır sonundaki ayraç: son alan boş
                    mMtF = mMtF + 1
                    If mMtF > UBound(mMtV) Then
                        ReDim Preserve mMtV(1 To 2 * mMtF)
                    End If
                    Exit Do
                End If
            Else
                i = i + 1
                If ch = vbCr And Mid$(s, i, 1) = vbLf Then i = i + 1
                son = True
            End If
        Loop Until son
    Loop
End Function

' Metin dosyasının ayracını ve kodlamasını bulur
Private Sub SniffText(ByVal path As String, ByRef delim As String, ByRef origin As Long)
    Dim f As Integer, n As Long, b() As Byte, i As Long, cSemi As Long, cComma As Long, cTab As Long, inQ As Boolean, ch As Long, good As Boolean, need As Long, seenHigh As Boolean
    f = FreeFile
    Open path For Binary Access Read As #f
    n = LOF(f)
    If n > 262144 Then n = 262144
    If n = 0 Then
        Close #f
        delim = ","
        origin = 65001
        Exit Sub
    End If
    ReDim b(0 To n - 1)
    Get #f, 1, b
    Close #f
    good = True
    i = 0
    Do While i < n
        ch = b(i)
        If ch >= 128 Then
            seenHigh = True
            If ch >= 194 And ch <= 223 Then
                need = 1
            ElseIf ch >= 224 And ch <= 239 Then
                need = 2
            ElseIf ch >= 240 And ch <= 244 Then
                need = 3
            Else
                good = False
                Exit Do
            End If
            Dim j As Long
            For j = 1 To need
                If i + j < n Then
                    If b(i + j) < 128 Or b(i + j) > 191 Then
                        good = False
                        Exit For
                    End If
                End If
            Next j
            If Not good Then Exit Do
            i = i + need
        End If
        i = i + 1
    Loop
    If good Then origin = 65001 Else origin = 1254
    For i = 0 To n - 1
        ch = b(i)
        If ch = 34 Then
            inQ = Not inQ
        ElseIf Not inQ Then
            If ch = 59 Then cSemi = cSemi + 1
            If ch = 44 Then cComma = cComma + 1
            If ch = 9 Then cTab = cTab + 1
        End If
    Next i
    If cTab > cSemi And cTab > cComma Then
        delim = vbTab
    ElseIf cSemi >= cComma And cSemi > 0 Then
        delim = ";"
    Else
        delim = ","
    End If
End Sub

Private Function OpenSource(ByVal path As String, ByRef wasOpen As Boolean, ByRef errMsg As String) As Object
    Dim wb As Object, delim As String, origin As Long, fi(1 To 256) As Variant, i As Long
    Set wb = ExistingBook(path)
    If Not wb Is Nothing Then
        wasOpen = True
        Set OpenSource = wb
        Exit Function
    End If
    wasOpen = False
    Set wb = ExistingBook(FileNameOf(path))
    If Not wb Is Nothing Then
        errMsg = "Aynı adlı başka bir dosya açık. Önce onu kapat."
        Exit Function
    End If
    On Error GoTo Fail
    If IsTextFile(path) Then
        ' Excel .csv uzantısında sütun türü ve ayraç ayarını yok sayar, "012" 12 olur: dosya burada okunur, bütün hücreler yazı kalır
        Set OpenSource = MetinKitap(path, errMsg)
        If Not OpenSource Is Nothing Or Len(errMsg) > 0 Then Exit Function
        ' Dosya doğrudan okunamadıysa (ağ adresi) Excel'in kendi yolu
        SniffText path, delim, origin
        For i = 1 To 256
            fi(i) = Array(i, 2)
        Next i
        Application.Workbooks.OpenText Filename:=path, Origin:=origin, DataType:=1, TextQualifier:=1, _
            Tab:=(delim = vbTab), Semicolon:=(delim = ";"), Comma:=(delim = ","), Space:=False, Other:=False, FieldInfo:=fi
        Set OpenSource = Application.ActiveWorkbook
    Else
        Set OpenSource = Application.Workbooks.Open(Filename:=path, UpdateLinks:=0, ReadOnly:=True, Password:="otopano-parola-yok", WriteResPassword:="otopano-parola-yok", IgnoreReadOnlyRecommended:=True, AddToMru:=False, Notify:=False)
    End If
    Exit Function
Fail:
    errMsg = "Açılamadı: " & Err.Description
    Err.Clear
End Function

Private Sub CloseSource(ByVal wb As Object, ByVal wasOpen As Boolean)
    If wb Is Nothing Then Exit Sub
    If Not wasOpen Then
        On Error Resume Next
        wb.Close SaveChanges:=False
        On Error GoTo 0
    End If
End Sub

' Kullanılan alanı 2B diziye alır, bölgenin üst satır numarasını döndürür
Private Function ReadUsed(ByVal ws As Object, ByRef arr As Variant) As Long
    Dim rng As Object, cell1(1 To 1, 1 To 1) As Variant
    Set rng = ws.UsedRange
    ReadUsed = rng.Row
    If rng.Cells.Count = 1 Then
        cell1(1, 1) = rng.Value
        arr = cell1
    Else
        arr = rng.Value
    End If
End Function

' ---------- 1. adım: Tara ----------

Public Sub Otopano_Tara()
    Dim choice As Variant, files As Variant, wbOut As Object, useCurrent As Boolean, srcBook As Object
    Set srcBook = Application.ActiveWorkbook
    choice = vbYes
    If Not srcBook Is Nothing Then
        If Not srcBook.IsAddin Then
            choice = MsgBox("Hangi tablolar taransın?" & vbCrLf & vbCrLf & "Evet: Dosya seçeceğim (birden çok seçebilirsin)" & vbCrLf & "Hayır: Açık dosyadaki sayfalar (" & srcBook.Name & ")", vbYesNoCancel + vbQuestion, "Otopano")
        End If
    End If
    If choice = vbCancel Then Exit Sub
    useCurrent = (choice = vbNo)
    If useCurrent Then
        files = Array(IIf(Len(srcBook.Path) > 0, srcBook.FullName, srcBook.Name))
    Else
        files = Application.GetOpenFilename(FileFilter:="Excel ve CSV,*.xlsx;*.xlsm;*.xlsb;*.xls;*.csv;*.txt;*.tsv", Title:="Birleştirilecek dosyaları seç (Ctrl ile birden çok)", MultiSelect:=True)
        If Not IsArray(files) Then Exit Sub
    End If
    BeginWork
    On Error GoTo Fail
    Set wbOut = Application.Workbooks.Add
    ScanFiles files, wbOut
    EndWork
    wbOut.Activate
    SheetByName(wbOut, SH_CTRL).Activate
    MsgBox "Tarama bitti." & IIf(mScanSkipped > 0, " Her dosyanın yalnız ilk sayfası seçili geldi, " & mScanSkipped & " sayfa seçilmedi.", "") & vbCrLf & "Yalnız Dahil sütununda Evet olan sayfalar birleştirilir ve panoya girer. Sütunu kontrol et, sonra Birleştir ve pano kur düğmesine bas.", vbInformation, "Otopano"
    Exit Sub
Fail:
    Dim m As String
    m = Err.Description
    EndWork
    MsgBox "Tarama durdu: " & m, vbExclamation, "Otopano"
End Sub

Private Sub ScanFiles(ByVal files As Variant, ByVal wbOut As Object)
    Dim i As Long, wb As Object, wasOpen As Boolean, errMsg As String, ws As Object, arr As Variant, top As Long, hdr As Long
    Dim wsC As Object, row As Long, sig As String, sigMap As Object, grp As String, nGroups As Long, c As Long, nC As Long, nameList As String, dataRows As Long, r As Long
    Dim allNames As Object, nAll As Long, wsL As Object, nm As String, k As String

    Dim firstInFile As Boolean
    mScanSkipped = 0
    Set wsC = PrepareControlSheet(wbOut)
    Set wsL = SheetByName(wbOut, SH_LISTS)
    Set sigMap = NewMap()
    Set allNames = NewMap()
    row = CTRL_FIRST
    For i = LBound(files) To UBound(files)
        Progress "taranıyor: " & FileNameOf(CStr(files(i)))
        errMsg = ""
        Set wb = Nothing
        Set wb = OpenSource(CStr(files(i)), wasOpen, errMsg)
        If wb Is Nothing Then
            wsC.Cells(row, 1).Value = "Hayır"
            wsC.Cells(row, 3).Value = "'" & FileNameOf(CStr(files(i)))
            wsC.Cells(row, 8).Value = "'" & errMsg
            wsC.Cells(row, 9).Value = "'" & files(i)
            row = row + 1
        Else
            firstInFile = True
            For Each ws In wb.Worksheets
                If ws.Visible = -1 And Application.WorksheetFunction.CountA(ws.UsedRange) > 0 Then
                    top = ReadUsed(ws, arr)
                    hdr = FindHeaderRow(arr)
                    nC = UBound(arr, 2)
                    dataRows = 0
                    For r = hdr + 1 To UBound(arr, 1)
                        For c = 1 To nC
                            If CellFilled(arr(r, c)) Then
                                dataRows = dataRows + 1
                                Exit For
                            End If
                        Next c
                    Next r
                    If dataRows > 0 Then
                        sig = ""
                        nameList = ""
                        Dim toSort() As String, n As Long
                        ReDim toSort(1 To nC)
                        n = 0
                        For c = 1 To nC
                            If hdr = 0 Then
                                nm = T2("Sütun ", "Column ") & c
                            ElseIf CellFilled(arr(hdr, c)) Then
                                nm = HeaderName(arr, hdr, c)
                            Else
                                nm = ""
                            End If
                            If Len(nm) > 0 Then
                                n = n + 1
                                toSort(n) = Fold(nm)
                                nameList = nameList & IIf(Len(nameList) > 0, ", ", "") & nm
                                k = Fold(nm)
                                If MapGet(allNames, k) = 0 Then
                                    nAll = nAll + 1
                                    MapSet allNames, k, nAll
                                    wsL.Cells(nAll, 3).Value = "'" & nm
                                End If
                            End If
                        Next c
                        sig = SortedJoin(toSort, n)
                        If MapGet(sigMap, sig) = 0 Then
                            nGroups = nGroups + 1
                            MapSet sigMap, sig, nGroups
                        End If
                        grp = GroupLabel(MapGet(sigMap, sig))
                        ' Dosyanın yalnız ilk sayfası işaretli gelir; diğerlerini kullanıcı seçer
                        wsC.Cells(row, 1).Value = IIf(firstInFile, "Evet", "Hayır")
                        If Not firstInFile Then mScanSkipped = mScanSkipped + 1
                        firstInFile = False
                        wsC.Cells(row, 2).Value = "'" & grp
                        wsC.Cells(row, 3).Value = "'" & FileNameOf(CStr(files(i)))
                        wsC.Cells(row, 4).Value = "'" & ws.Name
                        wsC.Cells(row, 5).Value = IIf(hdr > 0, top + hdr - 1, 0)
                        wsC.Cells(row, 6).Value = dataRows
                        wsC.Cells(row, 7).Value = n
                        wsC.Cells(row, 8).Value = "'" & nameList
                        wsC.Cells(row, 9).Value = "'" & files(i)
                        row = row + 1
                    End If
                End If
            Next ws
            CloseSource wb, wasOpen
        End If
    Next i
    If nAll > 0 Then ApplyColumnValidation wbOut, nAll
    FormatControlRows wsC, row - 1
End Sub

Private Function GroupLabel(ByVal n As Long) As String
    If n <= 26 Then
        GroupLabel = Chr$(64 + n)
    Else
        GroupLabel = "G" & n
    End If
End Function

Public Function SortedJoin(ByRef items() As String, ByVal n As Long) As String
    Dim i As Long, j As Long, tmp As String, r As String
    For i = 2 To n
        tmp = items(i)
        j = i - 1
        Do While j >= 1
            If StrComp(items(j), tmp, vbBinaryCompare) <= 0 Then Exit Do
            items(j + 1) = items(j)
            j = j - 1
        Loop
        items(j + 1) = tmp
    Next i
    For i = 1 To n
        r = r & items(i) & "|"
    Next i
    SortedJoin = r
End Function

Private Function PrepareControlSheet(ByVal wb As Object) As Object
    Dim ws As Object, wsF As Object, wsL As Object, i As Long, heads As Variant, conds As Variant
    Do While wb.Worksheets.Count < 3
        wb.Worksheets.Add
    Loop
    Set ws = wb.Worksheets(1)
    ws.Name = SH_CTRL
    Set wsF = wb.Worksheets(2)
    wsF.Name = SH_FILTER
    Set wsL = wb.Worksheets(3)
    wsL.Name = SH_LISTS

    wsL.Range("A1").Value = "Evet"
    wsL.Range("A2").Value = "Hayır"
    conds = Array("eşittir", "eşit değil", "içerir", "büyüktür", "küçüktür", "arasında")
    For i = 0 To 5
        wsL.Cells(i + 1, 2).Value = conds(i)
    Next i
    wsL.Visible = 0

    ws.Range("A1").Value = "Otopano"
    ws.Range("A1").Font.Size = 18
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = "Aynı Grup harfini taşıyan tablolar alt alta birleşir. Farklı harfler ayrı pano olur. Harfi değiştirerek grupları elle de birleştirebilirsin."
    ws.Range("A4").Value = "Toplam satırlarını çıkar"
    ws.Range("B4").Value = "Evet"
    ws.Range("A5").Value = "Yinelenen satırları çıkar"
    ws.Range("B5").Value = "Hayır"
    ws.Range("A6").Value = "Farklı yazımları birleştir"
    ws.Range("B6").Value = "Evet"
    AddListValidation ws.Range("B4:B6"), "=" & SH_LISTS & "!$A$1:$A$2"
    ws.Range("B4:B6").Interior.Color = RGB(255, 242, 204)

    heads = Array("Dahil", "Grup", "Dosya", "Sayfa", "Başlık satırı", "Veri satırı", "Sütun", "Sütunlar", "Tam yol")
    For i = 0 To 8
        ws.Cells(CTRL_FIRST - 1, i + 1).Value = heads(i)
    Next i
    StyleHeader ws.Range(ws.Cells(CTRL_FIRST - 1, 1), ws.Cells(CTRL_FIRST - 1, 9))

    wsF.Range("A1").Value = "İsteğe bağlı filtre: yalnızca koşula uyan satırlar birleşir. Boş bırakırsan tüm satırlar alınır. Birden çok satır VE ile çalışır."
    wsF.Range("A2").Value = "eşittir için birden çok değeri noktalı virgülle yaz: Marmara;Ege. Grup boşsa filtre, o sütunu içeren tüm gruplara uygulanır."
    heads = Array("Grup", "Sütun", "Koşul", "Değer", "İkinci değer (arasında)")
    For i = 0 To 4
        wsF.Cells(FILTER_FIRST - 1, i + 1).Value = heads(i)
    Next i
    StyleHeader wsF.Range(wsF.Cells(FILTER_FIRST - 1, 1), wsF.Cells(FILTER_FIRST - 1, 5))
    AddListValidation wsF.Range(wsF.Cells(FILTER_FIRST, 3), wsF.Cells(FILTER_FIRST + FILTER_ROWS - 1, 3)), "=" & SH_LISTS & "!$B$1:$B$6"
    wsF.Columns(1).ColumnWidth = 8
    wsF.Columns(2).ColumnWidth = 26
    wsF.Columns(3).ColumnWidth = 14
    wsF.Columns(4).ColumnWidth = 24
    wsF.Columns(5).ColumnWidth = 24
    Set PrepareControlSheet = ws
End Function

Private Sub ApplyColumnValidation(ByVal wb As Object, ByVal nAll As Long)
    Dim wsF As Object
    Set wsF = SheetByName(wb, SH_FILTER)
    AddListValidation wsF.Range(wsF.Cells(FILTER_FIRST, 2), wsF.Cells(FILTER_FIRST + FILTER_ROWS - 1, 2)), "=" & SH_LISTS & "!$C$1:$C$" & nAll
End Sub

Private Sub AddListValidation(ByVal rng As Object, ByVal source As String)
    On Error Resume Next
    rng.Validation.Delete
    rng.Validation.Add Type:=3, AlertStyle:=2, Formula1:=source
    On Error GoTo 0
End Sub

Private Sub StyleHeader(ByVal rng As Object)
    On Error Resume Next
    rng.Font.Bold = True
    rng.Font.Color = RGB(255, 255, 255)
    rng.Interior.Color = RGB(22, 32, 44)
    On Error GoTo 0
End Sub

Private Sub FormatControlRows(ByVal ws As Object, ByVal lastRow As Long)
    On Error Resume Next
    If lastRow >= CTRL_FIRST Then
        AddListValidation ws.Range(ws.Cells(CTRL_FIRST, 1), ws.Cells(lastRow, 1)), "=" & SH_LISTS & "!$A$1:$A$2"
        ws.Range(ws.Cells(CTRL_FIRST, 1), ws.Cells(lastRow, 2)).Interior.Color = RGB(255, 242, 204)
    End If
    ws.Columns(1).ColumnWidth = 26
    ws.Columns(2).ColumnWidth = 8
    ws.Columns(3).ColumnWidth = 30
    ws.Columns(4).ColumnWidth = 18
    ws.Columns(5).ColumnWidth = 12
    ws.Columns(6).ColumnWidth = 10
    ws.Columns(7).ColumnWidth = 8
    ws.Columns(8).ColumnWidth = 60
    ws.Columns(9).ColumnWidth = 40
    On Error GoTo 0
End Sub

' ---------- 2. adım: Birleştir ----------

Public Sub Otopano_Birlestir()
    Dim wb As Object
    Set wb = Application.ActiveWorkbook
    If Not RequireControl(wb) Then Exit Sub
    If Not ConfirmRebuild(wb) Then Exit Sub
    BeginWork
    On Error GoTo Fail
    MergeAll wb
    EndWork
    SheetByName(wb, SH_REPORT).Activate
    SayKodSor
    Exit Sub
Fail:
    Dim m As String
    m = Err.Description
    EndWork
    MsgBox "Birleştirme durdu: " & m, vbExclamation, "Otopano"
End Sub

' Tutar da olabilecek sütun kod okunduysa panodan düşer; bu, iş bitince söylenir
Private Sub SayKodSor()
    If Len(mSepSor) > 0 Then MsgBox mSepSor, vbInformation, "Otopano"
    If Len(mKodSor) > 0 Then MsgBox mKodSor & vbCrLf & T2("Tür, Sütunlar sayfasının Tip sütunundan değişir.", "Change it in the Tip column of the Sutunlar sheet."), vbInformation, "Otopano"
End Sub

Public Sub Otopano_BirlestirVePano()
    Dim wb As Object
    Set wb = Application.ActiveWorkbook
    If Not RequireControl(wb) Then Exit Sub
    If Not ConfirmRebuild(wb) Then Exit Sub
    BeginWork
    On Error GoTo Fail
    MergeAll wb
    BuildAllDashboards wb
    EndWork
    ActivateFirstPano wb
    SayKodSor
    Exit Sub
Fail:
    Dim m As String
    m = Err.Description
    EndWork
    MsgBox "İşlem durdu: " & m, vbExclamation, "Otopano"
End Sub

Public Sub Otopano_Pano()
    Dim wb As Object
    Set wb = Application.ActiveWorkbook
    If Not RequireControl(wb) Then Exit Sub
    If SheetByName(wb, SH_COLS) Is Nothing Then
        MsgBox "Önce birleştirme yapılmalı.", vbInformation, "Otopano"
        Exit Sub
    End If
    If Not ConfirmRebuild(wb) Then Exit Sub
    BeginWork
    On Error GoTo Fail
    BuildAllDashboards wb
    EndWork
    ActivateFirstPano wb
    Exit Sub
Fail:
    Dim m As String
    m = Err.Description
    EndWork
    MsgBox "Pano kurulamadı: " & m, vbExclamation, "Otopano"
End Sub

Private Function RequireControl(ByVal wb As Object) As Boolean
    If wb Is Nothing Then
        MsgBox "Önce Dosyaları tara düğmesini kullan.", vbInformation, "Otopano"
        Exit Function
    End If
    If SheetByName(wb, SH_CTRL) Is Nothing Then
        MsgBox "Bu dosyada Otopano sayfası yok. Önce Dosyaları tara düğmesini kullan.", vbInformation, "Otopano"
        Exit Function
    End If
    RequireControl = True
End Function

Private Function ConfirmRebuild(ByVal wb As Object) As Boolean
    Dim ws As Object, found As Boolean
    For Each ws In wb.Worksheets
        If Left$(ws.Name, 5) = "Pano_" Then found = True
    Next ws
    If found Then
        ConfirmRebuild = (MsgBox("Mevcut pano sayfaları silinip yeniden kurulacak. Elle yaptığın değişiklikler gider. Devam edilsin mi?", vbOKCancel + vbExclamation, "Otopano") = vbOK)
    Else
        ConfirmRebuild = True
    End If
End Function

Private Sub ActivateFirstPano(ByVal wb As Object)
    Dim ws As Object
    If mChartErrors > 0 Then MsgBox mChartErrors & " grafik veya dilimleyici kurulamadı. Tablolar ve diğer grafikler hazır.", vbExclamation, "Otopano"
    For Each ws In wb.Worksheets
        If Left$(ws.Name, 5) = "Pano_" Then
            ws.Activate
            Exit Sub
        End If
    Next ws
End Sub

Private Function SafeGroup(ByVal g As String) As String
    Dim i As Long, ch As String, r As String, f As String
    f = Fold(g)
    For i = 1 To Len(f)
        ch = Mid$(f, i, 1)
        If InStr("abcdefghijklmnopqrstuvwxyz0123456789", ch) > 0 Then r = r & ch
    Next i
    If Len(r) = 0 Then r = "x"
    SafeGroup = UCase$(Left$(r, 12))
End Function

Private Sub DeleteSheetIfAny(ByVal wb As Object, ByVal nm As String)
    Dim ws As Object
    Set ws = SheetByName(wb, nm)
    If Not ws Is Nothing Then ws.Delete
End Sub

Private Sub RemoveOutputs(ByVal wb As Object)
    Dim i As Long, ws As Object, n As String
    For i = wb.Worksheets.Count To 1 Step -1
        Set ws = wb.Worksheets(i)
        n = ws.Name
        If Left$(n, 5) = "Pano_" Or Left$(n, 6) = "Hesap_" Or Left$(n, 5) = "Veri_" Then ws.Delete
    Next i
    CleanSlicers wb
End Sub

Private Sub CleanSlicers(ByVal wb As Object)
    Dim i As Long
    On Error Resume Next
    For i = wb.SlicerCaches.Count To 1 Step -1
        wb.SlicerCaches(i).Delete
    Next i
    On Error GoTo 0
End Sub

Private Sub MergeAll(ByVal wb As Object)
    Dim wsC As Object, row As Long, lastRow As Long, groups As Object, order() As String, nG As Long, g As String, i As Long
    Dim wsR As Object, wsS As Object, saved As Object, savedKinds() As String, savedAggs() As String, nSaved As Long, reportRow As Long, colRow As Long

    Set wsC = SheetByName(wb, SH_CTRL)
    lastRow = LastRowOf(wsC, 3)
    Set groups = NewMap()
    ReDim order(1 To 16)
    For row = CTRL_FIRST To lastRow
        If Fold(CStr(wsC.Cells(row, 1).Value)) = "evet" Then
            g = CStr(wsC.Cells(row, 2).Value)
            If Len(g) > 0 Then
                If MapGet(groups, Fold(g)) = 0 Then
                    nG = nG + 1
                    MapSet groups, Fold(g), nG
                    If nG > UBound(order) Then ReDim Preserve order(1 To nG * 2)
                    order(nG) = g
                End If
            End If
        End If
    Next row
    If nG = 0 Then Err.Raise 513, , "Dahil edilen tablo yok."

    ' Kullanıcının elle değiştirdiği tipleri ve hesapları koru
    Set saved = NewMap()
    Set wsS = SheetByName(wb, SH_COLS)
    If Not wsS Is Nothing Then
        Dim lr As Long
        lr = LastRowOf(wsS, 1)
        ReDim savedKinds(1 To lr + 1)
        ReDim savedAggs(1 To lr + 1)
        For i = 4 To lr
            nSaved = nSaved + 1
            MapSet saved, Fold(CStr(wsS.Cells(i, 1).Value)) & "|" & Fold(CStr(wsS.Cells(i, 2).Value)), nSaved
            If CStr(wsS.Cells(i, 3).Value) <> CStr(wsS.Cells(i, 8).Value) Then savedKinds(nSaved) = CStr(wsS.Cells(i, 3).Value)
            savedAggs(nSaved) = CStr(wsS.Cells(i, 4).Value)
        Next i
    Else
        ReDim savedKinds(1 To 1)
        ReDim savedAggs(1 To 1)
    End If

    RemoveOutputs wb
    DeleteSheetIfAny wb, SH_REPORT
    DeleteSheetIfAny wb, SH_COLS
    Set wsR = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    wsR.Name = SH_REPORT
    Set wsS = wb.Worksheets.Add(After:=wsR)
    wsS.Name = SH_COLS
    PrepareReport wsR, wsS
    mKodSor = ""
    mSepSor = ""
    reportRow = 4
    colRow = 4
    For i = 1 To nG
        MergeGroup wb, order(i), reportRow, colRow, wsR, wsS, saved, savedKinds, savedAggs
    Next i
    FinishColumnsSheet wb, wsS, colRow - 1
    On Error Resume Next
    wsR.Columns.AutoFit
    wsR.Columns(1).ColumnWidth = 10
    On Error GoTo 0
End Sub

Private Sub PrepareReport(ByVal wsR As Object, ByVal wsS As Object)
    Dim heads As Variant, i As Long
    wsR.Range("A1").Value = "Birleştirme raporu"
    wsR.Range("A1").Font.Size = 16
    wsR.Range("A1").Font.Bold = True
    heads = Array("Grup", "Kaynak veya konu", "Sayfa", "Eklenen satır", "Çıkarılan toplam satırı", "Not")
    For i = 0 To 5
        wsR.Cells(3, i + 1).Value = heads(i)
    Next i
    StyleHeader wsR.Range("A3:F3")
    wsS.Range("A1").Value = "Tip veya Hesap yanlışsa buradan değiştir, sonra Birleştir ve pano kur düğmesine yeniden bas."
    wsS.Range("A1").Font.Bold = True
    heads = Array("Grup", "Sütun", "Tip", "Hesap", "Dolu oran", "Okunamayan", "Farklı değer", "Otomatik tip")
    For i = 0 To 7
        wsS.Cells(3, i + 1).Value = heads(i)
    Next i
    StyleHeader wsS.Range("A3:H3")
End Sub

Private Function KindName(ByVal k As Long) As String
    Select Case k
        Case K_NUM: KindName = "Sayı"
        Case K_DATE: KindName = "Tarih"
        Case K_CAT: KindName = "Kategori"
        Case K_TEXT: KindName = "Metin"
        Case K_CLOCK: KindName = T2("Saat", "Time")
        Case Else: KindName = "Kimlik"
    End Select
End Function

Private Function KindFromName(ByVal s As String) As Long
    Select Case Fold(s)
        Case "sayi": KindFromName = K_NUM
        Case "tarih": KindFromName = K_DATE
        Case "kategori": KindFromName = K_CAT
        Case "metin": KindFromName = K_TEXT
        Case "kimlik": KindFromName = K_ID
    End Select
End Function

Private Sub MergeGroup(ByVal wb As Object, ByVal g As String, ByRef reportRow As Long, ByRef colRow As Long, ByVal wsR As Object, ByVal wsS As Object, ByVal saved As Object, ByRef savedKinds() As String, ByRef savedAggs() As String)
    Dim wsC As Object, row As Long, lastRow As Long, nSrc As Long, srcs() As Variant, hdrs() As Variant, files() As Variant, sheetsIn() As Variant, notes() As String, cap As Long
    Dim wb2 As Object, wasOpen As Boolean, errMsg As String, ws As Object, arr As Variant, top As Long, hdrAbs As Long, path As String, shName As String, tops() As Long
    Set wsC = SheetByName(wb, SH_CTRL)
    lastRow = LastRowOf(wsC, 3)
    cap = lastRow - CTRL_FIRST + 1
    ReDim srcs(1 To cap)
    ReDim hdrs(1 To cap)
    ReDim files(1 To cap)
    ReDim sheetsIn(1 To cap)
    ReDim tops(1 To cap)
    For row = CTRL_FIRST To lastRow
        If Fold(CStr(wsC.Cells(row, 1).Value)) = "evet" And Fold(CStr(wsC.Cells(row, 2).Value)) = Fold(g) Then
            path = CStr(wsC.Cells(row, 9).Value)
            shName = CStr(wsC.Cells(row, 4).Value)
            Progress "okunuyor: " & FileNameOf(path) & " / " & shName
            errMsg = ""
            Set wb2 = Nothing
            Set wb2 = OpenSource(path, wasOpen, errMsg)
            If wb2 Is Nothing Then
                AddReport wsR, reportRow, g, FileNameOf(path), shName, 0, 0, errMsg
            Else
                Set ws = SheetByName(wb2, shName)
                If IsTextFile(path) And ws Is Nothing Then Set ws = wb2.Worksheets(1)
                If ws Is Nothing Then
                    AddReport wsR, reportRow, g, FileNameOf(path), shName, 0, 0, "Sayfa bulunamadı."
                Else
                    top = ReadUsed(ws, arr)
                    nSrc = nSrc + 1
                    srcs(nSrc) = arr
                    tops(nSrc) = top
                    hdrAbs = 0
                    If IsNumeric(wsC.Cells(row, 5).Value) Then hdrAbs = CLng(wsC.Cells(row, 5).Value)
                    If hdrAbs > 0 Then hdrs(nSrc) = hdrAbs - top + 1 Else hdrs(nSrc) = 0
                    files(nSrc) = FileNameOf(path)
                    sheetsIn(nSrc) = shName
                End If
                CloseSource wb2, wasOpen
            End If
        End If
    Next row
    If nSrc = 0 Then Exit Sub

    Dim dropTot As Boolean, dropDup As Boolean, mergeVar As Boolean
    dropTot = Fold(CStr(wsC.Range("B4").Value)) <> "hayir"
    dropDup = Fold(CStr(wsC.Range("B5").Value)) = "evet"
    mergeVar = Fold(CStr(wsC.Range("B6").Value)) <> "hayir"

    Dim outData As Variant, names() As String, nRows As Long, nCols As Long, statRead() As Long, statTot() As Long, i As Long
    Progress "birleştiriliyor: grup " & g
    CombineSources srcs, hdrs, files, sheetsIn, nSrc, dropTot, outData, names, nRows, nCols, statRead, statTot
    For i = 1 To nSrc
        AddReport wsR, reportRow, g, CStr(files(i)), CStr(sheetsIn(i)), statRead(i), statTot(i), ""
        srcs(i) = Empty
    Next i
    If nRows = 0 Then
        AddReport wsR, reportRow, g, "Grup", "", 0, 0, "Veri satırı kalmadı."
        Exit Sub
    End If

    ' Sütunlar: tip tespiti, dönüştürme, kullanıcı tercihleri
    Dim infos() As ColInfo, voteC As Long, voteD As Long, c As Long, idx As Long, force As Long
    ReDim infos(1 To nCols)
    GroupVotes outData, nRows, nCols, voteC, voteD
    For c = 1 To nCols
        Progress "temizleniyor: " & names(c)
        infos(c).Nm = names(c)
        force = 0
        idx = MapGet(saved, Fold(g) & "|" & Fold(names(c)))
        If idx > 0 Then force = KindFromName(savedKinds(idx))
        ConvertColumn outData, c, nRows, infos(c), voteC, voteD, mergeVar, force
        If idx > 0 Then
            If infos(c).Kind = K_NUM And Len(savedAggs(idx)) > 0 Then infos(c).AggSum = (Fold(savedAggs(idx)) = "toplam")
        End If
    Next c

    ' Filtre
    Dim nF As Long, fCols() As Long, fConds() As String, fV1() As Variant, fV2() As Variant
    ReadFilters wb, g, infos, nCols, nF, fCols, fConds, fV1, fV2, wsR, reportRow
    Dim keepFlag() As Byte, r As Long, nKeep As Long, nFiltered As Long, nDup As Long, dupMap As Object, k As String
    ReDim keepFlag(1 To nRows)
    Set dupMap = NewMap()
    For r = 1 To nRows
        If RowPasses(outData, r, infos, nF, fCols, fConds, fV1, fV2) Then
            k = RowKey(outData, r, nCols)
            If MapGet(dupMap, k) > 0 Then
                nDup = nDup + 1
                If Not dropDup Then
                    keepFlag(r) = 1
                    nKeep = nKeep + 1
                End If
            Else
                MapSet dupMap, k, 1
                keepFlag(r) = 1
                nKeep = nKeep + 1
            End If
        Else
            nFiltered = nFiltered + 1
        End If
    Next r
    Set dupMap = Nothing

    If nKeep > MAX_ROWS Then Err.Raise 513, , "Grup " & g & " Excel satır sınırını aşıyor (" & nKeep & " satır)."
    AddReport wsR, reportRow, g, "Grup özeti", "", nKeep, 0, "Filtreyle çıkan: " & nFiltered & ". Yinelenen: " & nDup & IIf(dropDup, " (çıkarıldı).", " (tutuldu, istersen Otopano sayfasından çıkar).")
    For c = 1 To nCols
        If infos(c).MergedKeys > 0 Then AddReport wsR, reportRow, g, infos(c).Nm, "", 0, 0, infos(c).MergedKeys & " değerin farklı yazımları birleşti."
        If infos(c).Invalid > 0 Then AddReport wsR, reportRow, g, infos(c).Nm, "", 0, 0, infos(c).Invalid & " değer okunamadı, boş sayıldı." & BadRows(infos(c).BadAt, infos(c).Invalid, tops, files, nSrc)
        If Len(infos(c).KodNot) > 0 Then AddReport wsR, reportRow, g, infos(c).Nm, "", 0, 0, infos(c).KodNot
        If infos(c).KodSor Then mKodSor = mKodSor & infos(c).Nm & ": " & infos(c).KodNot & vbCrLf
        If infos(c).SepSor Then mSepSor = mSepSor & infos(c).Nm & ": " & infos(c).KodNot & vbCrLf
    Next c

    ' Yardımcı dönem sütunları
    Dim dateCol As Long, grain As String, addCols As Long
    For c = 1 To nCols
        If infos(c).Kind = K_DATE And infos(c).Uniq > 1 Then
            dateCol = c
            Exit For
        End If
    Next c
    If dateCol > 0 Then
        grain = GrainFor(infos(dateCol).MinV, infos(dateCol).MaxV)
        addCols = 2
    End If

    ' Çıktı dizisi
    Dim out2 As Variant, o As Long, tc As Long
    tc = nCols + 2 + addCols
    ReDim out2(1 To nKeep + 1, 1 To tc)
    Dim labels() As String
    ReDim labels(1 To tc)
    For c = 1 To nCols
        labels(c) = names(c)
    Next c
    labels(nCols + 1) = UniqueLabel("Kaynak Dosya", labels, nCols)
    labels(nCols + 2) = UniqueLabel("Kaynak Sayfa", labels, nCols + 1)
    If addCols > 0 Then
        labels(nCols + 3) = UniqueLabel("Yıl", labels, nCols + 2)
        labels(nCols + 4) = UniqueLabel("Dönem", labels, nCols + 3)
    End If
    For c = 1 To tc
        out2(1, c) = labels(c)
    Next c
    For r = 1 To nRows
        If keepFlag(r) = 1 Then
            o = o + 1
            For c = 1 To nCols + 2
                out2(o + 1, c) = outData(r, c)
            Next c
            If addCols > 0 Then
                If Not IsEmpty(outData(r, dateCol)) Then
                    out2(o + 1, nCols + 3) = CDbl(Year(CDbl(outData(r, dateCol))))
                    out2(o + 1, nCols + 4) = PeriodLabel(CDbl(outData(r, dateCol)), grain)
                End If
            End If
        End If
    Next r
    outData = Empty

    ' Sayfaya yaz
    Dim wsD As Object, rng As Object, lo As Object, sg As String
    sg = SafeGroup(g)
    Set wsD = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    wsD.Name = "Veri_" & sg
    For c = 1 To tc
        If c <= nCols Then
            Select Case infos(c).Kind
                Case K_NUM
                    wsD.Columns(c).NumberFormat = NumFormatFor(infos(c))
                Case K_DATE
                    wsD.Columns(c).NumberFormat = OtoDF()
                Case K_CAT
                    If Not infos(c).Ordered Then wsD.Columns(c).NumberFormat = "@"
                Case Else
                    wsD.Columns(c).NumberFormat = "@"
            End Select
        ElseIf c <> nCols + 3 Then
            wsD.Columns(c).NumberFormat = "@"
        End If
    Next c
    Set rng = wsD.Range(wsD.Cells(1, 1), wsD.Cells(nKeep + 1, tc))
    rng.Value = KeepText(out2)
    If nKeep > 0 Then
        Set lo = wsD.ListObjects.Add(1, rng, , 1)
        lo.Name = "tbl" & sg
        On Error Resume Next
        lo.TableStyle = "TableStyleLight1"
        wsD.Rows(1).Font.Bold = True
        wsD.Range(wsD.Cells(1, 1), wsD.Cells(1, tc)).EntireColumn.AutoFit
        On Error GoTo 0
    End If

    ' Sütunlar sayfası
    For c = 1 To nCols
        wsS.Cells(colRow, 1).Value = "'" & g
        wsS.Cells(colRow, 2).Value = "'" & names(c)
        wsS.Cells(colRow, 3).Value = KindName(infos(c).Kind)
        wsS.Cells(colRow, 4).Value = IIf(infos(c).Kind = K_NUM, IIf(infos(c).AggSum, "Toplam", "Ortalama"), "")
        wsS.Cells(colRow, 5).Value = (nRows - infos(c).Missing - infos(c).Invalid) / nRows
        wsS.Cells(colRow, 5).NumberFormat = "0%"
        wsS.Cells(colRow, 6).Value = infos(c).Invalid
        wsS.Cells(colRow, 7).Value = infos(c).Uniq
        wsS.Cells(colRow, 8).Value = KindName(infos(c).AutoKind)
        If Len(infos(c).KodNot) > 0 Then wsS.Cells(colRow, 9).Value = "'" & infos(c).KodNot
        colRow = colRow + 1
    Next c
End Sub

Private Function UniqueLabel(ByVal baseName As String, ByRef labels() As String, ByVal n As Long) As String
    Dim i As Long, cand As String, k As Long, found As Boolean
    cand = baseName
    k = 1
    Do
        found = False
        For i = 1 To n
            If Fold(labels(i)) = Fold(cand) Then
                found = True
                Exit For
            End If
        Next i
        If Not found Then Exit Do
        k = k + 1
        cand = baseName & " " & k
    Loop
    UniqueLabel = cand
End Function

Private Function NumFormatFor(ByRef info As ColInfo) As String
    If info.Unit = "%" Then
        NumFormatFor = "#,##0.##""%"""
    ElseIf Len(info.Unit) > 0 Then
        NumFormatFor = "#,##0.00 """ & info.Unit & """"
    Else
        NumFormatFor = "#,##0.##"
    End If
End Function

' Okunamayan değerlerin dosyadaki satırları: " Satır: 14, 27"; birden çok kaynakta dosya adıyla
Private Function BadRows(ByVal at As String, ByVal n As Long, ByRef tops() As Long, ByRef files() As Variant, ByVal nSrc As Long) As String
    Dim p As Variant, i As Long, r As Long
    If Len(at) = 0 Then Exit Function
    p = Split(Mid$(at, 2), ",")
    For i = 0 To UBound(p)
        r = CLng(p(i))
        BadRows = BadRows & IIf(i > 0, ", ", "") & IIf(nSrc > 1, files(mSrcNo(r)) & " ", "") & (mSrcRow(r) + tops(mSrcNo(r)) - 1)
    Next i
    BadRows = T2(" Satır: ", " Row: ") & BadRows & IIf(n > 5, ", ...", "") & "."
End Function

Private Sub AddReport(ByVal wsR As Object, ByRef rowN As Long, ByVal g As String, ByVal a As String, ByVal b As String, ByVal n1 As Long, ByVal n2 As Long, ByVal note As String)
    wsR.Cells(rowN, 1).Value = "'" & g
    wsR.Cells(rowN, 2).Value = "'" & a
    wsR.Cells(rowN, 3).Value = "'" & b
    If n1 > 0 Then wsR.Cells(rowN, 4).Value = n1
    If n2 > 0 Then wsR.Cells(rowN, 5).Value = n2
    wsR.Cells(rowN, 6).Value = "'" & note
    rowN = rowN + 1
End Sub

Private Sub ReadFilters(ByVal wb As Object, ByVal g As String, ByRef infos() As ColInfo, ByVal nCols As Long, ByRef nF As Long, ByRef fCols() As Long, ByRef fConds() As String, ByRef fV1() As Variant, ByRef fV2() As Variant, ByVal wsR As Object, ByRef reportRow As Long)
    Dim wsF As Object, r As Long, grp As String, nm As String, cond As String, c As Long, hit As Long
    ReDim fCols(1 To FILTER_ROWS)
    ReDim fConds(1 To FILTER_ROWS)
    ReDim fV1(1 To FILTER_ROWS)
    ReDim fV2(1 To FILTER_ROWS)
    nF = 0
    Set wsF = SheetByName(wb, SH_FILTER)
    If wsF Is Nothing Then Exit Sub
    For r = FILTER_FIRST To FILTER_FIRST + FILTER_ROWS - 1
        nm = CStr(wsF.Cells(r, 2).Value)
        cond = Fold(CStr(wsF.Cells(r, 3).Value))
        If Len(nm) > 0 And Len(cond) > 0 Then
            grp = CStr(wsF.Cells(r, 1).Value)
            If Len(grp) = 0 Or Fold(grp) = Fold(g) Then
                hit = 0
                For c = 1 To nCols
                    If Fold(infos(c).Nm) = Fold(nm) Then
                        hit = c
                        Exit For
                    End If
                Next c
                If hit > 0 Then
                    nF = nF + 1
                    fCols(nF) = hit
                    fConds(nF) = cond
                    fV1(nF) = wsF.Cells(r, 4).Value
                    fV2(nF) = wsF.Cells(r, 5).Value
                ElseIf Len(grp) > 0 Then
                    AddReport wsR, reportRow, g, "Filtre", "", 0, 0, nm & " sütunu bu grupta yok, filtre atlandı."
                End If
            End If
        End If
    Next r
End Sub

Private Sub FinishColumnsSheet(ByVal wb As Object, ByVal wsS As Object, ByVal lastRow As Long)
    Dim wsL As Object, i As Long, kinds As Variant
    On Error Resume Next
    Set wsL = SheetByName(wb, SH_LISTS)
    kinds = Array("Sayı", "Tarih", "Kategori", "Metin", "Kimlik")
    For i = 0 To 4
        wsL.Cells(i + 1, 4).Value = kinds(i)
    Next i
    wsL.Range("E1").Value = "Toplam"
    wsL.Range("E2").Value = "Ortalama"
    If lastRow >= 4 Then
        AddListValidation wsS.Range(wsS.Cells(4, 3), wsS.Cells(lastRow, 3)), "=" & SH_LISTS & "!$D$1:$D$5"
        AddListValidation wsS.Range(wsS.Cells(4, 4), wsS.Cells(lastRow, 4)), "=" & SH_LISTS & "!$E$1:$E$2"
        wsS.Range(wsS.Cells(4, 3), wsS.Cells(lastRow, 4)).Interior.Color = RGB(255, 242, 204)
    End If
    wsS.Columns(1).ColumnWidth = 8
    wsS.Columns(2).ColumnWidth = 30
    wsS.Columns(3).ColumnWidth = 12
    wsS.Columns(4).ColumnWidth = 12
    wsS.Columns(5).ColumnWidth = 10
    wsS.Columns(6).ColumnWidth = 12
    wsS.Columns(7).ColumnWidth = 12
    wsS.Columns(8).ColumnWidth = 12
    On Error GoTo 0
End Sub

' ---------- 3. adım: Pano ----------

Private Sub BuildAllDashboards(ByVal wb As Object)
    Dim wsS As Object, r As Long, lastRow As Long, seen As Object, g As String, order() As String, nG As Long, i As Long, ws As Object, j As Long
    Set wsS = SheetByName(wb, SH_COLS)
    lastRow = LastRowOf(wsS, 1)
    Set seen = NewMap()
    ReDim order(1 To lastRow + 1)
    For r = 4 To lastRow
        g = CStr(wsS.Cells(r, 1).Value)
        If MapGet(seen, Fold(g)) = 0 Then
            nG = nG + 1
            MapSet seen, Fold(g), nG
            order(nG) = g
        End If
    Next r
    For j = wb.Worksheets.Count To 1 Step -1
        Set ws = wb.Worksheets(j)
        If Left$(ws.Name, 5) = "Pano_" Or Left$(ws.Name, 6) = "Hesap_" Then ws.Delete
    Next j
    CleanSlicers wb
    mChartErrors = 0
    For i = 1 To nG
        If Not SheetByName(wb, "Veri_" & SafeGroup(order(i))) Is Nothing Then
            Progress "pano kuruluyor: grup " & order(i)
            BuildDashboard wb, order(i), wsS, lastRow
        End If
    Next i
End Sub

Private Function ColIndexInTable(ByVal lo As Object, ByVal nm As String) As Long
    Dim i As Long
    For i = 1 To lo.ListColumns.Count
        If Fold(lo.ListColumns(i).Name) = Fold(nm) Then
            ColIndexInTable = i
            Exit Function
        End If
    Next i
End Function

Private Sub BuildDashboard(ByVal wb As Object, ByVal g As String, ByVal wsS As Object, ByVal lastRow As Long)
    Dim sg As String, wsD As Object, lo As Object, wsP As Object, wsH As Object, pc As Object, r As Long
    Dim mNames(1 To 40) As String, mSum(1 To 40) As Boolean, mScore(1 To 40) As Double, nM As Long
    Dim dNames(1 To 40) As String, dUniq(1 To 40) As Long, dOrd(1 To 40) As Boolean, nD As Long
    Dim kind As Long, colNm As String, uniqN As Long, fillRate As Double, mAbs(1 To 40) As Double, ii As Long, jj As Long, bigger As Long

    sg = SafeGroup(g)
    Set wsD = SheetByName(wb, "Veri_" & sg)
    If wsD.ListObjects.Count = 0 Then Exit Sub
    Set lo = wsD.ListObjects(1)

    For r = 4 To lastRow
        If Fold(CStr(wsS.Cells(r, 1).Value)) = Fold(g) Then
            colNm = CStr(wsS.Cells(r, 2).Value)
            kind = KindFromName(CStr(wsS.Cells(r, 3).Value))
            uniqN = CLng(wsS.Cells(r, 7).Value)
            fillRate = CDbl(wsS.Cells(r, 5).Value)
            If ColIndexInTable(lo, colNm) > 0 Then
                If kind = K_NUM And uniqN > 1 And nM < 40 Then
                    nM = nM + 1
                    mNames(nM) = colNm
                    mSum(nM) = Fold(CStr(wsS.Cells(r, 4).Value)) <> "ortalama"
                    ' Önce değer (büyüklük, aşağıda), başlık yalnız +3 ipucu
                    mScore(nM) = IIf(SumRank(colNm) > 0, 3, 0) + IIf(mSum(nM), 2, 0) + fillRate * 20
                    On Error Resume Next
                    mAbs(nM) = 0
                    mAbs(nM) = CDbl(wsD.Evaluate("SUMPRODUCT(ABS(N(+" & lo.ListColumns(colNm).DataBodyRange.Address & ")))"))
                    On Error GoTo 0
                ElseIf kind = K_CAT And uniqN >= 2 And uniqN <= 200 And nD < 40 Then
                    nD = nD + 1
                    dNames(nD) = colNm
                    dUniq(nD) = uniqN
                End If
            End If
        End If
    Next r
    For ii = 1 To nM
        bigger = 0
        For jj = 1 To nM
            If mAbs(jj) > mAbs(ii) Then bigger = bigger + 1
        Next jj
        If bigger < 4 Then mScore(ii) = mScore(ii) + 8 - bigger * 2
    Next ii
    SortMeasures mNames, mSum, mScore, nM
    SortDims dNames, dUniq, nD

    Dim hasDate As Boolean, yilName As String, donemName As String, cn As Long
    cn = lo.ListColumns.Count
    If cn >= 4 Then
        If Left$(Fold(lo.ListColumns(cn).Name), 5) = "donem" Then
            hasDate = True
            donemName = lo.ListColumns(cn).Name
            yilName = lo.ListColumns(cn - 1).Name
        End If
    End If
    Dim countField As String
    countField = lo.ListColumns(IIf(hasDate, cn - 3, cn - 1)).Name

    Set wsP = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    wsP.Name = "Pano_" & sg
    Set wsH = wb.Worksheets.Add(After:=wsP)
    wsH.Name = "Hesap_" & sg
    Set pc = wb.PivotCaches.Create(SourceType:=1, SourceData:=lo.Name)

    Dim pts() As Object, nPt As Long, nextCol As Long, chartTop As Double, cW As Double, cH As Double, leftX As Double, slot As Long
    ReDim pts(1 To 30)
    nextCol = 1
    leftX = 190
    cW = 440
    cH = 250
    FormatPanoSheet wb, wsP, g, leftX

    ' KPI satırı
    Dim kpiCol As Long, i As Long, pt As Object, cap As String
    kpiCol = 4
    For i = 1 To nM
        If i > 3 Then Exit For
        cap = AggCaption(mSum(i), mNames(i))
        Set pt = NewPivot(pc, wsH, nextCol, "ptK" & i & sg, 3)
        nPt = nPt + 1
        Set pts(nPt) = pt
        AddValue pt, mNames(i), mSum(i), cap, MeasureFormat(wsD, lo, mNames(i))
        PlaceKpi wsP, wsH, pt, kpiCol, cap, i = 1
        kpiCol = kpiCol + 4
    Next i
    cap = "Kayıt sayısı"
    Set pt = NewPivot(pc, wsH, nextCol, "ptKN" & sg, 3)
    nPt = nPt + 1
    Set pts(nPt) = pt
    AddCount pt, countField, cap
    PlaceKpi wsP, wsH, pt, kpiCol, cap, nM = 0

    chartTop = 118
    Dim m1 As String, m1Sum As Boolean, m1Cap As String, m1Fmt As String
    If nM > 0 Then
        m1 = mNames(1)
        m1Sum = mSum(1)
        m1Cap = AggCaption(m1Sum, m1)
        m1Fmt = MeasureFormat(wsD, lo, m1)
    Else
        m1Cap = "Kayıt sayısı"
    End If
    Dim wide As Double
    wide = cW * 2 + 8

    ' Trend
    If hasDate Then
        Set pt = NewPivot(pc, wsH, nextCol, "ptT" & sg, 3)
        nPt = nPt + 1
        Set pts(nPt) = pt
        pt.PivotFields(donemName).Orientation = 1
        AddFirstValue pt, nM, m1, m1Sum, m1Cap, m1Fmt, countField
        AddPivotChart wsP, pt, 4, leftX, chartTop, wide, cH, m1Cap & ", dönem bazında", False
        chartTop = chartTop + cH + 8
        Dim d1 As Long
        d1 = 0
        For i = 1 To nD
            If dUniq(i) <= 8 Then
                d1 = i
                Exit For
            End If
        Next i
        If d1 > 0 Then
            Set pt = NewPivot(pc, wsH, nextCol, "ptTS" & sg, dUniq(d1) + 3)
            nPt = nPt + 1
            Set pts(nPt) = pt
            pt.PivotFields(donemName).Orientation = 1
            pt.PivotFields(dNames(d1)).Orientation = 2
            AddFirstValue pt, nM, m1, m1Sum, m1Cap, m1Fmt, countField
            AddPivotChart wsP, pt, 4, leftX, chartTop, wide, cH, m1Cap & ", " & dNames(d1) & " bazında", True
            chartTop = chartTop + cH + 8
        End If
    End If

    ' Kırılım çubukları
    Dim col2 As Long, drawn As Long
    col2 = 0
    For i = 1 To nD
        If drawn >= 4 Then Exit For
        Set pt = NewPivot(pc, wsH, nextCol, "ptB" & i & sg, 3)
        nPt = nPt + 1
        Set pts(nPt) = pt
        pt.PivotFields(dNames(i)).Orientation = 1
        AddFirstValue pt, nM, m1, m1Sum, m1Cap, m1Fmt, countField
        SortTop pt, dNames(i), m1Cap, dUniq(i)
        AddPivotChart wsP, pt, 57, leftX + col2 * (cW + 8), chartTop, cW, cH, m1Cap & ", " & dNames(i) & " bazında", False
        drawn = drawn + 1
        col2 = col2 + 1
        If col2 = 2 Then
            col2 = 0
            chartTop = chartTop + cH + 8
        End If
    Next i

    ' İkinci ölçü
    If hasDate And nM >= 2 Then
        Dim cap2 As String
        cap2 = AggCaption(mSum(2), mNames(2))
        Set pt = NewPivot(pc, wsH, nextCol, "ptT2" & sg, 3)
        nPt = nPt + 1
        Set pts(nPt) = pt
        pt.PivotFields(donemName).Orientation = 1
        AddValue pt, mNames(2), mSum(2), cap2, MeasureFormat(wsD, lo, mNames(2))
        AddPivotChart wsP, pt, 4, leftX + col2 * (cW + 8), chartTop, cW, cH, cap2 & ", dönem bazında", False
        col2 = col2 + 1
        If col2 = 2 Then
            col2 = 0
            chartTop = chartTop + cH + 8
        End If
    End If
    If col2 <> 0 Then chartTop = chartTop + cH + 8

    ' Isı tablosu (iki kategori)
    Dim h1 As Long, h2 As Long
    For i = 1 To nD
        If dUniq(i) <= 12 Then
            If h1 = 0 Then
                h1 = i
            ElseIf h2 = 0 Then
                h2 = i
            End If
        End If
    Next i
    If h1 > 0 And h2 > 0 Then
        Dim heatRow As Long
        heatRow = RowAtTop(wsP, chartTop) + 1
        wsP.Cells(heatRow, 4).Value = "'" & m1Cap & ", " & dNames(h1) & " ve " & dNames(h2)
        wsP.Cells(heatRow, 4).Font.Bold = True
        Set pt = pc.CreatePivotTable(TableDestination:=wsP.Cells(heatRow + 1, 4), TableName:="ptH" & sg)
        nPt = nPt + 1
        Set pts(nPt) = pt
        pt.PivotFields(dNames(h1)).Orientation = 1
        pt.PivotFields(dNames(h2)).Orientation = 2
        AddFirstValue pt, nM, m1, m1Sum, m1Cap, m1Fmt, countField
        On Error Resume Next
        pt.ColumnGrand = False
        pt.RowGrand = False
        pt.TableStyle2 = "PivotStyleLight1"
        Dim cs As Object
        Set cs = pt.DataBodyRange.FormatConditions.AddColorScale(2)
        cs.ColorScaleCriteria(1).FormatColor.Color = RGB(205, 226, 251)
        cs.ColorScaleCriteria(2).FormatColor.Color = RGB(37, 106, 191)
        On Error GoTo 0
    End If

    ' Dilimleyiciler: panodaki isteğe bağlı filtreler
    Dim slTop As Double, sn As Long
    slTop = 118
    If hasDate Then AddSlicer wb, wsP, pts, nPt, yilName, sg, sn, slTop
    For i = 1 To nD
        If sn >= 5 Then Exit For
        If dUniq(i) <= 60 Then AddSlicer wb, wsP, pts, nPt, dNames(i), sg, sn, slTop
    Next i

    wsH.Visible = 0
    wsP.Activate
    On Error Resume Next
    Application.ActiveWindow.DisplayGridlines = False
    Application.ActiveWindow.Zoom = 90
    wsP.Range("A1").Select
    On Error GoTo 0
End Sub

Private Function RowAtTop(ByVal ws As Object, ByVal y As Double) As Long
    Dim r As Long
    r = 1
    Do While ws.Cells(r + 1, 1).Top < y And r < 1000
        r = r + 1
    Loop
    RowAtTop = r + 1
End Function

Private Sub SortMeasures(ByRef names() As String, ByRef sums() As Boolean, ByRef scores() As Double, ByVal n As Long)
    Dim i As Long, j As Long, a As String, b As Boolean, s As Double
    For i = 2 To n
        a = names(i)
        b = sums(i)
        s = scores(i)
        j = i - 1
        Do While j >= 1
            If scores(j) >= s Then Exit Do
            names(j + 1) = names(j)
            sums(j + 1) = sums(j)
            scores(j + 1) = scores(j)
            j = j - 1
        Loop
        names(j + 1) = a
        sums(j + 1) = b
        scores(j + 1) = s
    Next i
End Sub

Private Function DimScore(ByVal u As Long) As Long
    If u <= 8 Then
        DimScore = 3
    ElseIf u <= 20 Then
        DimScore = 2
    ElseIf u <= 50 Then
        DimScore = 1
    End If
End Function

Private Sub SortDims(ByRef names() As String, ByRef uniqs() As Long, ByVal n As Long)
    Dim i As Long, j As Long, a As String, u As Long
    For i = 2 To n
        a = names(i)
        u = uniqs(i)
        j = i - 1
        Do While j >= 1
            If DimScore(uniqs(j)) >= DimScore(u) Then Exit Do
            names(j + 1) = names(j)
            uniqs(j + 1) = uniqs(j)
            j = j - 1
        Loop
        names(j + 1) = a
        uniqs(j + 1) = u
    Next i
End Sub

Private Function AggCaption(ByVal isSum As Boolean, ByVal nm As String) As String
    If isSum Then
        AggCaption = "Toplam " & nm
    Else
        AggCaption = "Ortalama " & nm
    End If
End Function

Private Function MeasureFormat(ByVal wsD As Object, ByVal lo As Object, ByVal nm As String) As String
    Dim idx As Long
    idx = ColIndexInTable(lo, nm)
    MeasureFormat = "#,##0"
    If idx > 0 Then
        On Error Resume Next
        Dim f As String
        f = lo.ListColumns(idx).DataBodyRange.Cells(1, 1).NumberFormat
        If InStr(f, "%") > 0 Then
            MeasureFormat = "#,##0.0""%"""
        ElseIf InStr(f, """") > 0 Then
            MeasureFormat = "#,##0" & Mid$(f, InStr(f, " """))
        End If
        On Error GoTo 0
    End If
End Function

Private Sub AddFirstValue(ByVal pt As Object, ByVal nMeasures As Long, ByVal m1 As String, ByVal m1Sum As Boolean, ByVal m1Cap As String, ByVal m1Fmt As String, ByVal countField As String)
    If nMeasures > 0 Then
        AddValue pt, m1, m1Sum, m1Cap, m1Fmt
    Else
        AddCount pt, countField, m1Cap
    End If
End Sub

Private Function NewPivot(ByVal pc As Object, ByVal wsH As Object, ByRef nextCol As Long, ByVal nm As String, ByVal widthCols As Long) As Object
    Dim pt As Object
    Set pt = pc.CreatePivotTable(TableDestination:=wsH.Cells(3, nextCol), TableName:=nm)
    nextCol = nextCol + widthCols + 2
    On Error Resume Next
    pt.ColumnGrand = False
    pt.RowGrand = False
    On Error GoTo 0
    Set NewPivot = pt
End Function

Private Sub AddValue(ByVal pt As Object, ByVal fieldName As String, ByVal isSum As Boolean, ByVal cap As String, ByVal fmt As String)
    Dim pf As Object
    Set pf = pt.AddDataField(pt.PivotFields(fieldName), cap, IIf(isSum, -4157, -4106))
    On Error Resume Next
    pf.NumberFormat = fmt
    On Error GoTo 0
End Sub

Private Sub AddCount(ByVal pt As Object, ByVal fieldName As String, ByVal cap As String)
    Dim pf As Object
    Set pf = pt.AddDataField(pt.PivotFields(fieldName), cap, -4112)
    On Error Resume Next
    pf.NumberFormat = "#,##0"
    On Error GoTo 0
End Sub

Private Sub SortTop(ByVal pt As Object, ByVal fieldName As String, ByVal dataCap As String, ByVal uniqN As Long)
    Dim pf As Object
    On Error Resume Next
    Set pf = pt.PivotFields(fieldName)
    pf.AutoSort 2, dataCap
    If uniqN > 10 Then pf.PivotFilters.Add Type:=1, DataField:=pt.DataFields(1), Value1:=10
    On Error GoTo 0
End Sub

Private Sub PlaceKpi(ByVal wsP As Object, ByVal wsH As Object, ByVal pt As Object, ByVal col As Long, ByVal cap As String, ByVal isHero As Boolean)
    Dim src As Object, cellV As Object
    Set src = pt.DataBodyRange.Cells(1, 1)
    wsP.Cells(3, col).Value = "'" & cap
    wsP.Cells(3, col).Font.Size = 10
    wsP.Cells(3, col).Font.Color = RGB(82, 81, 78)
    Set cellV = wsP.Cells(4, col)
    cellV.Formula = "='" & wsH.Name & "'!" & src.Address
    cellV.NumberFormat = src.NumberFormat
    cellV.Font.Bold = True
    cellV.Font.Size = IIf(isHero, 28, 20)
    cellV.HorizontalAlignment = -4131
End Sub

Private Sub FormatPanoSheet(ByVal wb As Object, ByVal wsP As Object, ByVal g As String, ByVal leftX As Double)
    wsP.Cells.Interior.Color = RGB(252, 252, 251)
    wsP.Columns(1).ColumnWidth = 1
    wsP.Columns(2).ColumnWidth = 12
    wsP.Columns(3).ColumnWidth = 12
    wsP.Range("D1").Value = "Pano: grup " & g
    wsP.Range("D1").Font.Size = 16
    wsP.Range("D1").Font.Bold = True
    wsP.Rows(4).RowHeight = 38
    Dim x As Long
    x = 2
    Do While wsP.Cells(1, 4).Left < leftX And x < 200
        wsP.Columns(2).ColumnWidth = wsP.Columns(2).ColumnWidth + 1
        x = x + 1
    Loop
End Sub

Private Sub AddPivotChart(ByVal wsP As Object, ByVal pt As Object, ByVal chartType As Long, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal title As String, ByVal multi As Boolean)
    Dim sh As Object, ch As Object, i As Long, pal As Variant, s As Object
    On Error GoTo ChartFail
    Set sh = wsP.Shapes.AddChart(chartType, x, y, w, h)
    Set ch = sh.Chart
    ch.SetSourceData pt.TableRange1
    On Error Resume Next
    ch.ChartType = chartType
    ch.HasTitle = True
    ch.ChartTitle.Text = title
    ch.ChartTitle.Font.Size = 12
    ch.ChartTitle.Font.Bold = True
    ch.ShowAllFieldButtons = False
    ch.HasLegend = multi
    If multi Then ch.Legend.Position = -4160
    pal = Array(RGB(42, 120, 214), RGB(235, 104, 52), RGB(27, 175, 122), RGB(237, 161, 0), RGB(232, 123, 164), RGB(0, 131, 0), RGB(98, 80, 214), RGB(227, 73, 72))
    For i = 1 To ch.SeriesCollection.Count
        Set s = ch.SeriesCollection(i)
        If chartType = 4 Then
            s.Format.Line.ForeColor.RGB = pal((i - 1) Mod 8)
            s.Format.Line.Weight = 2
            s.MarkerStyle = -4142
        Else
            s.Format.Fill.ForeColor.RGB = pal(0)
        End If
    Next i
    If chartType = 57 Then
        ch.Axes(1).ReversePlotOrder = True
        ch.ChartGroups(1).GapWidth = 45
        ch.SeriesCollection(1).HasDataLabels = True
        ch.HasAxis(2) = False
        ch.Axes(2).HasMajorGridlines = False
    Else
        ch.Axes(2).MajorGridlines.Format.Line.ForeColor.RGB = RGB(225, 224, 217)
    End If
    ch.ChartArea.Format.Line.Visible = False
    On Error GoTo 0
    Exit Sub
ChartFail:
    mChartErrors = mChartErrors + 1
    Err.Clear
End Sub

Private Sub AddSlicer(ByVal wb As Object, ByVal wsP As Object, ByRef pts() As Object, ByVal nPt As Long, ByVal fieldName As String, ByVal sg As String, ByRef sn As Long, ByRef slTop As Double)
    Dim sc As Object, sl As Object, i As Long, h As Double
    On Error Resume Next
    Set sc = wb.SlicerCaches.Add2(pts(1), fieldName)
    Err.Clear
    On Error GoTo Skip
    If sc Is Nothing Then Set sc = wb.SlicerCaches.Add(pts(1), fieldName)
    For i = 2 To nPt
        sc.PivotTables.AddPivotTable pts(i)
    Next i
    sn = sn + 1
    h = 170
    Set sl = sc.Slicers.Add(wsP, , "sl" & sg & sn, fieldName, slTop, 6, 172, h)
    slTop = slTop + h + 6
    Exit Sub
Skip:
    ' Eski sürümde dilimleyici yoksa pano yine kullanılabilir
    mChartErrors = mChartErrors + 1
    Err.Clear
End Sub

' ---------- Şerit ve menü ----------

Public Sub OtopanoRibbon(control As Object)
    Select Case control.ID
        Case "otopanoTara": Otopano_Tara
        Case "otopanoBirlestir": Otopano_BirlestirVePano
        Case "otopanoPano": Otopano_Pano
    End Select
End Sub

Public Sub Auto_Open()
    If Not HAS_RIBBON Then BuildMenu
End Sub

Public Sub Auto_Close()
    RemoveMenu
End Sub

Private Sub RemoveMenu()
    Dim b As Object
    On Error Resume Next
    Set b = Application.CommandBars("Worksheet Menu Bar").FindControl(Tag:=MENU_TAG)
    Do While Not b Is Nothing
        b.Delete
        Set b = Nothing
        Set b = Application.CommandBars("Worksheet Menu Bar").FindControl(Tag:=MENU_TAG)
    Loop
    On Error GoTo 0
End Sub

Private Function TempFolder() As String
    Dim s As String
    s = Environ$("TEMP")
    If Len(s) = 0 Then s = Environ$("TMP")
    If Len(s) = 0 Then s = CurDir$
    If Right$(s, 1) <> Application.PathSeparator Then s = s & Application.PathSeparator
    TempFolder = s
End Function

Private Sub BuildMenu()
    Dim m As Object, pre As String
    RemoveMenu
    On Error Resume Next
    pre = "'" & ThisWorkbook.Name & "'!"
    Set m = Application.CommandBars("Worksheet Menu Bar").Controls.Add(Type:=10, Temporary:=True)
    m.Caption = "Otopano"
    m.Tag = MENU_TAG
    AddMenuItem m, "1. Dosyaları tara", pre & "Otopano_Tara"
    AddMenuItem m, "2. Birleştir ve pano kur", pre & "Otopano_BirlestirVePano"
    AddMenuItem m, "Yalnızca panoyu yenile", pre & "Otopano_Pano"
    On Error GoTo 0
End Sub

Private Sub AddMenuItem(ByVal m As Object, ByVal cap As String, ByVal act As String)
    Dim b As Object
    Set b = m.Controls.Add(Type:=1, Temporary:=True)
    b.Caption = cap
    b.OnAction = act
    b.Style = 2
End Sub

' Kod içe aktarıldıysa tek seferlik kurulum: kendini eklenti olarak kaydeder ve etkinleştirir.
Public Sub Otopano_Kur()
    Dim target As String, a As Object, tmp As String, tmp2 As String, ok As Boolean, stamp As String
    target = Application.UserLibraryPath & "Otopano.xlam"
    If MsgBox("Otopano şu klasöre eklenti olarak kurulacak ve Excel'e kendi sekmesi eklenecek:" & vbCrLf & target, vbOKCancel + vbQuestion, "Otopano") <> vbOK Then Exit Sub
    On Error GoTo Fail
    Application.DisplayAlerts = False
    On Error Resume Next
    ' Eski sürüm yüklüyse önce kapatılır (dosya kilitli kalmasın); ad Excel sürümüne göre "Otopano" ya da "Otopano.xlam"
    For Each a In Application.AddIns
        If LCase$(a.Name) = "otopano.xlam" Then a.Installed = False
    Next a
    Set a = Nothing
    Err.Clear
    On Error GoTo Fail
    stamp = Format$(Now, "hhmmss")
    tmp = TempFolder() & "Otopano_kur_" & stamp & ".xlam"
    tmp2 = TempFolder() & "Otopano_kopya_" & stamp & ".xlam"
    ThisWorkbook.SaveAs Filename:=tmp, FileFormat:=55
    ' Bazı Excel sürümlerinde SaveAs .xlam dosyasını yazar ama açık kitap eski biçimde kalır;
    ' o durumda kopya kitaptan değil, yazılan .xlam dosyasından alınır (makrolar korunur)
    If StrComp(ThisWorkbook.FullName, tmp, vbTextCompare) = 0 Then
        ThisWorkbook.SaveCopyAs tmp2
    Else
        FileCopy tmp, tmp2
    End If
    On Error Resume Next
    ok = ZipInjectRibbon(tmp2, target)
    If Err.Number <> 0 Then ok = False
    Err.Clear
    On Error GoTo Fail
    If Not ok Then FileCopy tmp2, target
    On Error Resume Next
    Kill tmp2
    On Error GoTo Fail
    Set a = Application.AddIns.Add(Filename:=target, CopyFile:=False)
    a.Installed = True
    Application.DisplayAlerts = True
    If ok Then
        MsgBox "Kurulum bitti. Şeritte Otopano sekmesi açıldı. Görünmezse Excel'i kapatıp aç." & vbCrLf & vbCrLf & "Başkasına vermek için bu dosyayı paylaşabilirsin:" & vbCrLf & target, vbInformation, "Otopano"
        ThisWorkbook.Close SaveChanges:=False
    Else
        BuildMenu
        MsgBox "Eklenti kuruldu ama sekme eklenemedi. Düğmeler Eklentiler sekmesinde, Otopano menüsünde.", vbExclamation, "Otopano"
    End If
    Exit Sub
Fail:
    Application.DisplayAlerts = True
    stamp = Err.Description & " (" & Err.Number & ")"
    MsgBox "Kurulum olmadı: " & stamp, vbExclamation, "Otopano"
End Sub
