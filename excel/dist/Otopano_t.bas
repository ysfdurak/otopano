Attribute VB_Name = "Otopano"
Option Explicit
Private mScanSkipped As Long

' Otopano: ayni bicimdeki Excel/CSV dosyalarini birlestirir, temizler, pano kurar.
' Excel 2010 ve sonrasi (Windows). Harici kutuphane veya Power Query gerektirmez.
' Kaynak dosyalar salt okunur acilir ve asla degistirilmez.

Private Const HAS_RIBBON As Boolean = False
Private Const SH_CTRL As String = "Otopano"
Private Const SH_FILTER As String = "Filtre"
Private Const SH_COLS As String = "Sutunlar"
Private Const SH_REPORT As String = "Rapor"
Private Const SH_LISTS As String = "Listeler"
Private Const CTRL_FIRST As Long = 10
Private Const FILTER_FIRST As Long = 4
Private Const FILTER_ROWS As Long = 30
Private Const MAX_ROWS As Long = 1048000

Private Const K_NUM As Long = 1
Private Const K_DATE As Long = 2
Private Const K_CAT As Long = 3
Private Const K_TEXT As Long = 4
Private Const K_ID As Long = 5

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
End Type

Private mMissing As String
Private mWasCalc As Long
Private mWasScreen As Boolean
Private mWasEvents As Boolean
Private mWasAlerts As Boolean
Private mWasSec As Long
Private mBusy As Boolean
Private mChartErrors As Long

' ---------- Metin ---------

Private Const MENU_TAG As String = "OtopanoMenu"

' Otopano: sik kullanilan Excel formullerini fareyle secimle yazar.
' Sonuc gercek formuldur. Formuller Ingilizce yazilir, Excel kendi dilinde gosterir (VLOOKUP -> DUSEYARA).
' Excel 2010 ve sonrasi (Windows). Mevcut veriyi ezmez, yeni sutun acar.


Private Type TableCtx
    ws As Object
    hdrRow As Long
    firstRow As Long
    lastRow As Long
    firstCol As Long
    lastCol As Long
    destCol As Long
    outWs As Object
    prefix As String
    identFirst As Boolean
End Type

Private Type MisItem
    KeyRaw As String
    ListRaw As String
    KeyIsNum As Boolean
    ListIsNum As Boolean
    Cnt As Long
    Reason As String
    Detail As String
    Safe As Boolean
    FixKey As Boolean
End Type

Private mOutMode As String
Private mLog() As String
Private mLogN As Long
Private mBuf As String
Private mStepCmd As String
Private mStepWrote As Boolean
Private mStepSheet As String
Private mStepActive As String
Private mStepExtra As String
Private mInMismatch As Boolean
Private mStepFix As Boolean
Private mReplay As Boolean
Private mQ() As String
Private mQN As Long
Private mQI As Long
Private mRepWs As Object
Private mRepAbort As Boolean
Private mRepNotes As String
Private mRepFix As Boolean
Private mFixN As Long
Private mFixCells() As Object
Private mFixOld() As Variant
Private mUndoSheet As Object
Private mUndoAddr As String
Private mUndoData As Variant


Private Type GSpec
    Kind As String
    X As String
    X2 As String
    Y As String
    Agg As String
    Grain As String
    Top As Long
    WhereCol As String
    WhereVals As String
    Years As String
    AsColumn As Boolean
    Note As String
    K As String
    Y2 As String
    X3 As String
End Type

Private mPN As Long
Private mPNames() As String
Private mPKind() As Long
Private mPSum() As Boolean
Private mPUniq() As Long
Private mPOrd() As Boolean
Private mPVals() As String
Private mPMin() As Double
Private mPMax() As Double
Private mPWs As Object
Private mPHdr As Long
Private mPFirst As Long
Private mPLast As Long
Private mPCol1 As Long
Private mPHasHdr As Boolean
Private mLastPtName As String

' ---------- Tablo okuma ve profil ----------


Private mKB As Long
Private mRibTr As Collection
Private mKN As Long
Private mKC As Long
Private mNoDraw As Boolean
Private mKNote As String
Private mKOther As Boolean


Private Const VURGU_RENK As Long = 10092543
Private mSynNames As String
Private mSynVals() As String
Private mSynN As Long
Private mFoldIds As String
Private mFoldVals(1 To 20) As String

' ---------- Hizli ve temizleme ----------

' ---------- Excel surumu, makrosuz formul paketi (=OTO.), eski Excel uyumu ----------
' Surum adina bakilmaz: Excel'e kucuk bir formul hesaplatilir, calisan ozellik kullanilir.
Private mCapDone As Boolean
Private mCapDyn As Boolean
Private mCapLam As Boolean
Private mCapRgx As Boolean

' ---------- Yonetici ozeti (Excel): veriyi tani, kuralla ozet sayfasi kur ----------
' HTML'deki ozet.js ile ayni kurallar. Roller sutun adlarindan degil, degerlerden cikarilir;
' adlar yalnizca etiket olarak kullanilir. Kartlar, cumle ve tablolar canli formuldur.
Private oProf As String
Private mRpKey As String
Private mRpOk As Boolean
Private oDate As Long
Private oExp As Long
Private oMove As Long
Private oTgt As Long
Private oMin As Long
Private oMax As Long
Private oPrice As Long
Private oQty As Long
Private oVal As Long
Private oMain As Long
Private oItem As Long
Private oDims(1 To 4) As Long
Private oND As Long
Private oExtra(1 To 4) As Long
Private oNR As Long
Private oRLab(1 To 2) As String
Private oRNum(1 To 2) As Long
Private oRDen(1 To 2) As Long
Private oRPct(1 To 2) As Boolean
Private oNX As Long
Private oLow As Boolean
Private oSeries As Boolean
Private oRows As Long
Private oAgg As String
Private mOS As Object
Private mOzAlertRow As Long
' Satirlari goster komutu icin: per (donem araligi), eq (rapor tarihi), bos (tarih suzgeci yok)
Private mOzDrill As String
' Kirilim sirasi: bu donemin degeri (grafikteki deger) once gelsin
Private mBrkDv As Variant
' Ozet sayfasindaki sutun adlari (yeni satirlar ozete girsin diye aralik adla, son dolu satira kadar)
Private mOzNames() As String
Private mOzNmN As Long
Private mOzNoNm As Boolean
Private mOzLastNm As String
Private mBrkLo As Double
Private mBrkHi As Double
' Kayit defteri yoksa (or. LibreOffice) onceki rapor bu oturumda tutulur
Private mOzReg As String
Private oFDim(1 To 3) As Long
Private oFCell(1 To 3) As String
Private oNF As Long
Private oTotCol As Long
Private oSkip() As Boolean
Private oNSkip As Long
Private oClosed As Long
Private oClosedV As String
' Aykiri satirlar (tarayicidaki dropOutliers ile ayni kural): sutun ve deger ciftleri, $B$4 Haric/Dahil secimine bagli
Private oNOut As Long
Private oOutC() As Long
Private oOutV() As Double
Private oNotes As String
Private oNV() As Variant
Private oSt() As Double
Private oXAgg(1 To 4) As String
Private oTplName As String
Private oTplInfo As String
Private tA(1 To 13) As Long
Private tDims(1 To 4) As Long
Private tND As Long

' ---------- Dil: Turkce / Ingilizce ----------
' Varsayilan: OTOPANO_LANG ortam degiskeni (tr/en), yoksa kayitli secim, yoksa Office arayuz dili (Turkce degilse Ingilizce).
' Metinler kaynakta Turkce durur; Ingilizcede LX sozlukten karsiligini verir. Karsiligi olmayan metin oldugu gibi kalir.

Private mLang As Long
Private mLx As Collection
Private mRib As Object

' Kup arsivi. Kurallar HTML'deki src/arsiv_core.js ile aynidir; iki tarafin demo ciktisi test/ar/arsiv_esit.py ile karsilastirilir.
' - Her cekim bir calistirmadir: zaman, kup, filtreler, duzen, okunan deger, yeni/degisen/kalkan/geri gelen.
' - Anahtar: kup + duzen + butun alan=deger ciftleri (filtre alanlari dahil). Olcu basina bir deger.
' - Yeni eklenir; degismeyene dokunulmaz; degisen guncellenir ve eski/yeni deger gunluge yazilir.
' - Kaynaktan kalkan silinmez, isaretlenir (kapsam: ayni kup, ayni duzen, bu cekimin filtre degerleri). Geri gelen yeniden aktif olur.
' Depo: SQLite (SQLite3 ODBC surucusu), yoksa Access (ACE). Ikisi de yoksa demo bellekte calisir; gercek arsiv yazilmaz.

' Cekim (normallestirilmis)
Private arKup As String
Private arFlN() As String
Private arFlV() As String
Private arNF As Long
Private arRK() As String
Private arNR As Long
Private arVR() As Long
Private arVM() As String
Private arVV() As Double
Private arNV As Long
Private arLay As String
Private arFtext As String
' Kurulan satir
Private arRwN() As String
Private arRwV() As String
Private arRwND As Long
Private arRwM() As String
Private arRwX() As Variant
Private arRwNV As Long
' Okunan kayitlar (bir kup ve duzen)
Private arfSid() As Long
Private arfRk() As String
Private arfYil() As Variant
Private arfOl() As String
Private arfDg() As Double
Private arfDu() As String
Private arfIlk() As Long
Private arfN As Long
' Calistirma kayitlari (bellek deposunda kaydin kendisi, dosyada okunan kopya)
Private arrId() As Long
Private arrZ() As String
Private arrKup() As String
Private arrDuz() As String
Private arrTur() As String
Private arrFil() As String
Private arrSat() As Long
Private arrYeni() As Long
Private arrDeg() As Long
Private arrKal() As Long
Private arrGeri() As Long
Private arrN As Long
' Bellek deposu
Private arkKup() As String
Private arkDuz() As String
Private arkRk() As String
Private arkYil() As Variant
Private arkN As Long
Private arsSid() As Long
Private arsOl() As String
Private arsDg() As Double
Private arsDu() As String
Private arsIlk() As Long
Private arsSon() As Long
Private arsKal() As Variant
Private arsN As Long
Private arsIdx As Object
Private argRun() As Long
Private argSid() As Long
Private argOl() As String
Private argEs() As Variant
Private argYe() As Variant
Private argZ() As String
Private argTur() As String
Private argN As Long
' Baglanti
Private arBk As String
Private arCn As Object
Private arPath As String
Private arErr As String
Private arMemOk As Boolean
Private arBackup As String
' Son calistirmanin sonucu
Private arResRun As Long
Private arResSatir As Long
Private arResYeni As Long
Private arResDeg As Long
Private arResKal As Long
Private arResGeri As Long
' Yil arsivi sonucu
Private aryUye() As String
Private aryRun() As Long
Private arySat() As Long
Private aryYeni() As Long
Private aryDeg() As Long
Private aryKal() As Long
Private aryN As Long
Private arcM() As String
Private arcA() As Double
Private arcY() As Double
Private arcOk() As Boolean
Private arcCnt As Long
Private aryOk As Boolean
Private aryErr As String
' Rapor
Private arpF() As String
Private arpNF As Long
Private arpM() As String
Private arpNM As Long
Private arpRk() As String
Private arpV() As Variant
Private arpKay() As String
Private arpYil() As Variant
Private arpGir() As String
Private arpN As Long
Private aryyYil() As Variant
Private aryyKay() As String
Private aryySat() As Long
Private aryyTop() As Double
Private aryyN As Long
Private arpLive As String
Private arpArc As String
' Kaynak: "demo" ya da "pivot"
Private arSrc As String
Private arPt As Object
Private arTech As String
' Demo kup
Private ardFrom As Long
Private ardTo As Long
Private ardLast As Long
Private ardVer As Long
Private ardLay As String
Private ardPageG As String
Private ardPageAy As String
Private arTrace As String
Private arDemoBk As Long
Private arDemoDir As String
Private arSkipBk As Boolean

Public Function TX(ByVal s As String) As String
    ' Kaynak kod ASCII kalsin diye Turkce harfler \uXXXX olarak saklanir.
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


Public Function Fold(ByVal s As String) As String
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
    Fold = LCase$(CleanSpaces(r))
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


' Hucre degerini ortak bicime getirir: Empty, String, Double veya Date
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
                NormCell = LX(TX("Hay\u0131r"))
            End If
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            NormCell = CDbl(v)
        Case Else
            NormCell = Empty
    End Select
End Function


' ---------- Hizli arama: Windows'ta sozluk, digerlerinde Collection ----------

Private Function NewMap() As Object
    Dim d As Object
    On Error Resume Next
    Set d = CreateObject("Scripting.Dictionary")
    On Error GoTo 0
    If d Is Nothing Then
        Set NewMap = New Collection
    Else
        Set NewMap = d
    End If
End Function


Private Function MapGet(ByVal m As Object, ByVal k As String) As Long
    ' Bulunamazsa 0 doner. Degerler 1 ve ustu tamsayidir.
    If TypeName(m) = "Dictionary" Then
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
    If TypeName(m) = "Dictionary" Then
        m.Item(k) = v
    Else
        On Error Resume Next
        m.Remove "k" & k
        Err.Clear
        On Error GoTo 0
        m.Add v, "k" & k
    End If
End Sub


' ---------- Sayi ----------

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
    Dim s As String, i As Long, toks As Variant
    s = v
    s = Replace(s, " ", "")
    s = Replace(s, ChrW$(160), "")
    s = Replace(s, ChrW$(8239), "")
    toks = Array(ChrW$(8378), "$", ChrW$(8364), ChrW$(163), "%", "tl", "try", "usd", "eur", "gbp")
    For i = LBound(toks) To UBound(toks)
        s = StripPrefix(s, CStr(toks(i)))
        s = StripSuffix(s, CStr(toks(i)))
    Next i
    StripNum = s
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


Public Function LooksNumeric(ByVal v As String) As Boolean
    Dim s As String, i As Long, ch As String, p As Long, e As String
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
    LooksNumeric = True
End Function


Private Function CountChar(ByVal s As String, ByVal ch As String) As Long
    CountChar = Len(s) - Len(Replace(s, ch, ""))
End Function


Private Function GroupedThree(ByVal s As String, ByVal sep As String) As Boolean
    ' 1.234 veya 12,500 kalibi: ayractan sonra tam uc rakam, basta 1-9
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
    ' Degerin kendisi ayraci belli ediyorsa sutun genelindeki tahmini gecersiz kilar
    If CountChar(t, ",") > 0 And CountChar(t, ".") > 0 Then
        If InStrRev(t, ",") > InStrRev(t, ".") Then decSep = "," Else decSep = "."
    ElseIf CountChar(t, ",") > 1 Then
        decSep = "."
    ElseIf CountChar(t, ".") > 1 Then
        decSep = ","
    End If
    If decSep = "," Then
        t = Replace(t, ".", "")
        t = Replace(t, ",", ".")
    Else
        t = Replace(t, ",", "")
    End If
    If CountChar(t, ".") > 1 Then Exit Function
    If neg Then ParseNum = -Val(t) Else ParseNum = Val(t)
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
    ' a.b.c, a/b/c veya a-b-c parcalarina ayirir (ayraclar ayni olmak zorunda degil)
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


Private Function DateOrderOf(ByRef data As Variant, ByVal c As Long, ByVal nRows As Long) As String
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
    If mdy > dmy Then DateOrderOf = "mdy" Else DateOrderOf = "dmy"
End Function


' ---------- Sutun adi ipuclari ----------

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
    IsIdName = TokenHit(toks, "id no kod kodu code numara numarasi number nr tc tckn telefon tel phone sku uuid guid barkod barcode posta zip plaka eposta email mail iban key anahtar", "")
End Function


Private Function IsDimName(ByVal toks As Variant) As Boolean
    IsDimName = TokenHit(toks, "yil year ay month ceyrek quarter hafta week gun day donem period sinif grade kat", "")
End Function


Private Function IsMeasureName(ByVal toks As Variant) As Boolean
    IsMeasureName = TokenHit(toks, "kar yas age boy", "stok mevcut eldeki envanter deger hedef butce kota koli palet emniyet kritik maks ciro gelir satis tutar revenue sales amount profit toplam total adet aded miktar quantity qty gider maliyet cost harcama expense bakiye balance sayi count fiyat price oran rate ratio puan skor score yuzde percent marj margin ortalama avg average mean sicaklik temp derece maas salary sure duration kilo agirlik weight hacim volume")
End Function


Private Function IsMeanName(ByVal toks As Variant) As Boolean
    IsMeanName = TokenHit(toks, "yas age boy nps", "fiyat price oran rate ratio puan skor score yuzde percent marj margin ortalama avg average mean sicaklik temp derece maas salary sure duration kilo agirlik weight")
End Function


Private Function SumRank(ByVal nm As String) As Long
    Dim toks As Variant, list As Variant, i As Long
    toks = NameTokens(nm)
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


' ---------- Sutun tipi ve donusturme ----------

Private Sub ConvertColumn(ByRef data As Variant, ByVal c As Long, ByVal nRows As Long, ByRef info As ColInfo, ByVal voteComma As Long, ByVal voteDot As Long, ByVal mergeVariants As Boolean, ByVal forceKind As Long)
    Dim r As Long, v As Variant, nP As Long, dateHits As Long, numHits As Long, leadZero As Long
    Dim vc As Long, vd As Long, ambC As Long, ambD As Long, s As String, order As String, vote As String
    Dim decSep As String, toks As Variant, auto As Long, allInt As Boolean, seen As Object, u As Long, nNum As Long
    Dim parsed As Variant, nMin As Double, nMax As Double, lenA As Long, lenOk As Boolean

    toks = NameTokens(info.Nm)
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
            Case vbString
                nP = nP + 1
                s = CStr(v)
                If Not IsEmpty(ParseDateText(s, order)) Then dateHits = dateHits + 1
                If LooksNumeric(s) Then
                    numHits = numHits + 1
                    If Len(s) > 1 And Left$(s, 1) = "0" And OnlyDigits(s) Then leadZero = leadZero + 1
                    vote = DecimalVote(s)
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
    info.Dec = decSep

    If nP = 0 Then
        auto = K_TEXT
    ElseIf dateHits / nP >= 0.85 Then
        auto = K_DATE
    ElseIf numHits / nP >= 0.85 Then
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
        If IsIdName(toks) And allInt Then
            auto = K_ID
        ElseIf allInt And nNum >= 5 And lenOk And lenA >= 8 And Not IsMeasureName(toks) Then
            ' Barkod, sicil gibi hep ayni uzunlukta uzun numara: tekrar etse de kimlik
            auto = K_ID
        ElseIf allInt And u = nNum And nNum > 20 And Not IsMeasureName(toks) And (nMax - nMin + 1 <= 3 * u Or (lenOk And lenA >= 7)) Then
            ' Degerden: sirali/yogun numara ya da hep ayni uzunlukta uzun numara ise kimlik
            auto = K_ID
        ElseIf allInt And IsDimName(toks) And Not IsMeasureName(toks) Then
            auto = K_CAT
            info.Ordered = True
        ElseIf allInt And u <= 6 And nNum >= u * 3 And Not IsMeasureName(toks) And MonthIndex(info.Nm) = 0 Then
            auto = K_CAT
            info.Ordered = True
        End If
    End If

    info.AutoKind = auto
    If forceKind > 0 Then info.Kind = forceKind Else info.Kind = auto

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
                    ' Cok farkli deger varsa kategori degil serbest metindir
                    If nP > 0 Then
                        If (info.Uniq > 50 And info.Uniq / nP > 0.5) Or (info.Uniq = nP And nP > 20) Then
                            If IsIdName(toks) Then info.Kind = K_ID Else info.Kind = K_TEXT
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
    ' Yazim karsilastirma anahtari: Turkce katlama ve kenar noktalama temizligi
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
            If TypeName(varMap) = "Dictionary" Then vk = s Else vk = CaseCode(s)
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
    ' Collection buyuk/kucuk harfe duyarsiz oldugu icin harf duzenini de anahtara katar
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


' ---------- Tablo sekli ----------

Private Function IsTextHeaderCell(ByVal v As Variant) As Boolean
    Dim s As String
    If VarType(v) <> vbString Then Exit Function
    s = CStr(v)
    If Len(s) = 0 Then Exit Function
    If LooksNumeric(s) Then Exit Function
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


' Baslik satirini bulur. 0 donerse baslik yoktur veya sayfa bostur.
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


' Sutun adlarini baslik satirindan okur; bossa "Sutun N" verir.
Private Function HeaderName(ByRef arr As Variant, ByVal hdr As Long, ByVal c As Long) As String
    Dim s As String
    If hdr > 0 Then
        If Not IsError(arr(hdr, c)) Then s = CleanSpaces(CStr(arr(hdr, c)))
    End If
    If Len(s) = 0 Then s = TX("S\u00FCtun ") & c
    HeaderName = s
End Function


' ---------- Birlestirme (Excel'e dokunmayan saf hesap) ----------

' srcs(i): 2B dizi, hdrs(i): baslik satiri (0 = basliksiz)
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
                k = Fold(TX("S\u00FCtun ") & c)
            End If
            If Len(k) = 0 Then
                If ColumnHasData(arr, hdr, c) Then k = Fold(TX("S\u00FCtun ") & c)
            End If
            If Len(k) > 0 Then
                ' Ayni dosyada ayni adli iki sutun varsa ikincisi ayri tutulur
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
    ' Her cagri ayri bir dizi uretir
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


' Filtre: fCols sutun no, fConds katlanmis kosul, fV1/fV2 ham degerler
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
    ' Filtrede yazilan degeri sutunun turune cevirir
    FilterNumber = Empty
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        FilterNumber = CDbl(CDate(v))
    ElseIf VarType(v) = vbString Then
        If kind = K_DATE Then
            FilterNumber = ParseDateText(CStr(v), "dmy")
        Else
            Dim dv As String
            dv = DecimalVote(CStr(v))
            If dv = "." Then
                FilterNumber = ParseNum(CStr(v), ".")
            Else
                FilterNumber = ParseNum(CStr(v), ",")
            End If
        End If
    ElseIf IsNumeric(v) Then
        FilterNumber = CDbl(v)
    End If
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
                If Not IsEmpty(na) Then hit = (x = CDbl(na))
                If cond = "esittir" Then CondHolds = hit Else CondHolds = Not hit
                Exit Function
            End If
            parts = Split(CStr(a), ";")
            For i = LBound(parts) To UBound(parts)
                If isNum Then
                    Dim np As Variant
                    np = FilterNumber(CleanSpaces(CStr(parts(i))), kind)
                    If Not IsEmpty(np) Then
                        If x = CDbl(np) Then hit = True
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
            If isNum And Not IsEmpty(na) Then CondHolds = x > CDbl(na)
        Case "kucuktur"
            If isNum And Not IsEmpty(na) Then CondHolds = x < CDbl(na)
        Case "arasinda"
            If isNum And Not IsEmpty(na) And Not IsEmpty(nb) Then CondHolds = (x >= CDbl(na) And x <= CDbl(nb))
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


' Donem etiketi: tarih araligina gore gun, ay, ceyrek veya yil
Public Function PeriodLabel(ByVal x As Double, ByVal grain As String) As String
    Select Case grain
        Case "day"
            PeriodLabel = DateIso(x)
        Case "month"
            PeriodLabel = Year(x) & "-" & Right$("0" & Month(x), 2)
        Case "quarter"
            PeriodLabel = Year(x) & TX(" \u00C7") & (Int((Month(x) - 1) / 3) + 1)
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


' Metin dosyasinin ayracini ve kodlamasini bulur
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
        errMsg = LX(TX("Ayn\u0131 adl\u0131 ba\u015Fka bir dosya a\u00E7\u0131k. \u00D6nce onu kapat."))
        Exit Function
    End If
    On Error GoTo Fail
    If IsTextFile(path) Then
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
    errMsg = LX(TX("A\u00E7\u0131lamad\u0131: ")) & Err.Description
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


' Kullanilan alani 2B diziye alir, bolgenin ust satir numarasini dondurur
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


' ---------- 1. adim: Tara ----------

Public Sub Otopano_Tara()
    Dim choice As Variant, files As Variant, wbOut As Object, useCurrent As Boolean, srcBook As Object
    Set srcBook = Application.ActiveWorkbook
    choice = vbYes
    If Not srcBook Is Nothing Then
        If Not srcBook.IsAddin Then
            choice = MsgBox(LX(TX("Hangi tablolar tarans\u0131n?")) & vbCrLf & vbCrLf & LX(TX("Evet: Dosya se\u00E7ece\u011Fim (birden \u00E7ok se\u00E7ebilirsin)")) & vbCrLf & LX(TX("Hay\u0131r: A\u00E7\u0131k dosyadaki sayfalar (")) & srcBook.Name & ")", vbYesNoCancel + vbQuestion, "Otopano")
        End If
    End If
    If choice = vbCancel Then Exit Sub
    useCurrent = (choice = vbNo)
    If useCurrent Then
        files = Array(IIf(Len(srcBook.Path) > 0, srcBook.FullName, srcBook.Name))
    Else
        files = Application.GetOpenFilename(FileFilter:="Excel ve CSV,*.xlsx;*.xlsm;*.xlsb;*.xls;*.csv;*.txt;*.tsv", Title:=LX(TX("Birle\u015Ftirilecek dosyalar\u0131 se\u00E7 (Ctrl ile birden \u00E7ok)")), MultiSelect:=True)
        If Not IsArray(files) Then Exit Sub
    End If
    BeginWork
    On Error GoTo Fail
    Set wbOut = Application.Workbooks.Add
    ScanFiles files, wbOut
    EndWork
    wbOut.Activate
    SheetByName(wbOut, SH_CTRL).Activate
    MsgBox LX("Tarama bitti.") & IIf(mScanSkipped > 0, LX(TX(" Her dosyan\u0131n yaln\u0131z ilk sayfas\u0131 se\u00E7ili geldi, ")) & mScanSkipped & LX(TX(" sayfa se\u00E7ilmedi.")), "") & vbCrLf & LX(TX("Yaln\u0131z Dahil s\u00FCtununda Evet olan sayfalar birle\u015Ftirilir ve panoya girer. S\u00FCtunu kontrol et, sonra Birle\u015Ftir ve pano kur d\u00FC\u011Fmesine bas.")), vbInformation, "Otopano"
    Exit Sub
Fail:
    Dim m As String
    m = Err.Description
    EndWork
    MsgBox LX("Tarama durdu: ") & m, vbExclamation, "Otopano"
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
        Progress LX(TX("taran\u0131yor: ")) & FileNameOf(CStr(files(i)))
        errMsg = ""
        Set wb = Nothing
        Set wb = OpenSource(CStr(files(i)), wasOpen, errMsg)
        If wb Is Nothing Then
            wsC.Cells(row, 1).Value = LX(TX("Hay\u0131r"))
            wsC.Cells(row, 3).Value = FileNameOf(CStr(files(i)))
            wsC.Cells(row, 8).Value = errMsg
            wsC.Cells(row, 9).Value = files(i)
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
                                nm = TX("S\u00FCtun ") & c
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
                                    wsL.Cells(nAll, 3).Value = nm
                                End If
                            End If
                        Next c
                        sig = SortedJoin(toSort, n)
                        If MapGet(sigMap, sig) = 0 Then
                            nGroups = nGroups + 1
                            MapSet sigMap, sig, nGroups
                        End If
                        grp = GroupLabel(MapGet(sigMap, sig))
                        ' Dosyanin yalniz ilk sayfasi isaretli gelir; digerlerini kullanici secer
                        wsC.Cells(row, 1).Value = IIf(firstInFile, "Evet", LX(TX("Hay\u0131r")))
                        If Not firstInFile Then mScanSkipped = mScanSkipped + 1
                        firstInFile = False
                        wsC.Cells(row, 2).Value = grp
                        wsC.Cells(row, 3).Value = FileNameOf(CStr(files(i)))
                        wsC.Cells(row, 4).Value = ws.Name
                        wsC.Cells(row, 5).Value = IIf(hdr > 0, top + hdr - 1, 0)
                        wsC.Cells(row, 6).Value = dataRows
                        wsC.Cells(row, 7).Value = n
                        wsC.Cells(row, 8).Value = "'" & nameList
                        wsC.Cells(row, 9).Value = files(i)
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
    wsL.Range("A2").Value = LX(TX("Hay\u0131r"))
    conds = Array(TX("e\u015Fittir"), TX("e\u015Fit de\u011Fil"), TX("i\u00E7erir"), TX("b\u00FCy\u00FCkt\u00FCr"), TX("k\u00FC\u00E7\u00FCkt\u00FCr"), TX("aras\u0131nda"))
    For i = 0 To 5
        wsL.Cells(i + 1, 2).Value = conds(i)
    Next i
    wsL.Visible = 0

    ws.Range("A1").Value = "Otopano"
    ws.Range("A1").Font.Size = 18
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = LX(TX("Ayn\u0131 Grup harfini ta\u015F\u0131yan tablolar alt alta birle\u015Fir. Farkl\u0131 harfler ayr\u0131 pano olur. Harfi de\u011Fi\u015Ftirerek gruplar\u0131 elle de birle\u015Ftirebilirsin."))
    ws.Range("A4").Value = TX("Toplam sat\u0131rlar\u0131n\u0131 \u00E7\u0131kar")
    ws.Range("B4").Value = "Evet"
    ws.Range("A5").Value = TX("Yinelenen sat\u0131rlar\u0131 \u00E7\u0131kar")
    ws.Range("B5").Value = LX(TX("Hay\u0131r"))
    ws.Range("A6").Value = LX(TX("Farkl\u0131 yaz\u0131mlar\u0131 birle\u015Ftir"))
    ws.Range("B6").Value = "Evet"
    AddListValidation ws.Range("B4:B6"), "=" & SH_LISTS & "!$A$1:$A$2"
    ws.Range("B4:B6").Interior.Color = RGB(255, 242, 204)

    heads = Array("Dahil", "Grup", LX("Dosya"), LX("Sayfa"), TX("Ba\u015Fl\u0131k sat\u0131r\u0131"), TX("Veri sat\u0131r\u0131"), LX(TX("S\u00FCtun")), LX(TX("S\u00FCtunlar")), "Tam yol")
    For i = 0 To 8
        ws.Cells(CTRL_FIRST - 1, i + 1).Value = heads(i)
    Next i
    StyleHeader ws.Range(ws.Cells(CTRL_FIRST - 1, 1), ws.Cells(CTRL_FIRST - 1, 9))

    wsF.Range("A1").Value = TX("\u0130ste\u011Fe ba\u011Fl\u0131 filtre: yaln\u0131zca ko\u015Fula uyan sat\u0131rlar birle\u015Fir. Bo\u015F b\u0131rak\u0131rsan t\u00FCm sat\u0131rlar al\u0131n\u0131r. Birden \u00E7ok sat\u0131r VE ile \u00E7al\u0131\u015F\u0131r.")
    wsF.Range("A2").Value = TX("e\u015Fittir i\u00E7in birden \u00E7ok de\u011Feri noktal\u0131 virg\u00FClle yaz: Marmara;Ege. Grup bo\u015Fsa filtre, o s\u00FCtunu i\u00E7eren t\u00FCm gruplara uygulan\u0131r.")
    heads = Array("Grup", LX(TX("S\u00FCtun")), LX(TX("Ko\u015Ful")), LX(TX("De\u011Fer")), TX("\u0130kinci de\u011Fer (aras\u0131nda)"))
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


' ---------- 2. adim: Birlestir ----------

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
    Exit Sub
Fail:
    Dim m As String
    m = Err.Description
    EndWork
    MsgBox LX(TX("Birle\u015Ftirme durdu: ")) & m, vbExclamation, "Otopano"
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
    Exit Sub
Fail:
    Dim m As String
    m = Err.Description
    EndWork
    MsgBox LX(TX("\u0130\u015Flem durdu: ")) & m, vbExclamation, "Otopano"
End Sub


Public Sub Otopano_Pano()
    Dim wb As Object
    Set wb = Application.ActiveWorkbook
    If Not RequireControl(wb) Then Exit Sub
    If SheetByName(wb, SH_COLS) Is Nothing Then
        MsgBox LX(TX("\u00D6nce birle\u015Ftirme yap\u0131lmal\u0131.")), vbInformation, "Otopano"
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
    MsgBox LX(TX("Pano kurulamad\u0131: ")) & m, vbExclamation, "Otopano"
End Sub


Private Function RequireControl(ByVal wb As Object) As Boolean
    If wb Is Nothing Then
        MsgBox LX(TX("\u00D6nce Dosyalar\u0131 tara d\u00FC\u011Fmesini kullan.")), vbInformation, "Otopano"
        Exit Function
    End If
    If SheetByName(wb, SH_CTRL) Is Nothing Then
        MsgBox LX(TX("Bu dosyada Otopano sayfas\u0131 yok. \u00D6nce Dosyalar\u0131 tara d\u00FC\u011Fmesini kullan.")), vbInformation, "Otopano"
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
        ConfirmRebuild = (MsgBox(LX(TX("Mevcut pano sayfalar\u0131 silinip yeniden kurulacak. Elle yapt\u0131\u011F\u0131n de\u011Fi\u015Fiklikler gider. Devam edilsin mi?")), vbOKCancel + vbExclamation, "Otopano") = vbOK)
    Else
        ConfirmRebuild = True
    End If
End Function


Private Sub ActivateFirstPano(ByVal wb As Object)
    Dim ws As Object
    If mChartErrors > 0 Then MsgBox mChartErrors & LX(TX(" grafik veya dilimleyici kurulamad\u0131. Tablolar ve di\u011Fer grafikler haz\u0131r.")), vbExclamation, "Otopano"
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
    If nG = 0 Then Err.Raise 513, , LX("Dahil edilen tablo yok.")

    ' Kullanicinin elle degistirdigi tipleri ve hesaplari koru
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
    wsR.Range("A1").Value = LX(TX("Birle\u015Ftirme raporu"))
    wsR.Range("A1").Font.Size = 16
    wsR.Range("A1").Font.Bold = True
    heads = Array("Grup", "Kaynak veya konu", LX("Sayfa"), LX(TX("Eklenen sat\u0131r")), LX(TX("\u00C7\u0131kar\u0131lan toplam sat\u0131r\u0131")), "Not")
    For i = 0 To 5
        wsR.Cells(3, i + 1).Value = heads(i)
    Next i
    StyleHeader wsR.Range("A3:F3")
    wsS.Range("A1").Value = LX(TX("Tip veya Hesap yanl\u0131\u015Fsa buradan de\u011Fi\u015Ftir, sonra Birle\u015Ftir ve pano kur d\u00FC\u011Fmesine yeniden bas."))
    wsS.Range("A1").Font.Bold = True
    heads = Array("Grup", LX(TX("S\u00FCtun")), "Tip", LX("Hesap"), "Dolu oran", "Okunamayan", LX(TX("Farkl\u0131 de\u011Fer")), "Otomatik tip")
    For i = 0 To 7
        wsS.Cells(3, i + 1).Value = heads(i)
    Next i
    StyleHeader wsS.Range("A3:H3")
End Sub


Private Function KindName(ByVal k As Long) As String
    Select Case k
        Case K_NUM: KindName = TX("Say\u0131")
        Case K_DATE: KindName = LX("Tarih")
        Case K_CAT: KindName = LX("Kategori")
        Case K_TEXT: KindName = LX("Metin")
        Case Else: KindName = LX("Kimlik")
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
    Dim wb2 As Object, wasOpen As Boolean, errMsg As String, ws As Object, arr As Variant, top As Long, hdrAbs As Long, path As String, shName As String
    Set wsC = SheetByName(wb, SH_CTRL)
    lastRow = LastRowOf(wsC, 3)
    cap = lastRow - CTRL_FIRST + 1
    ReDim srcs(1 To cap)
    ReDim hdrs(1 To cap)
    ReDim files(1 To cap)
    ReDim sheetsIn(1 To cap)
    For row = CTRL_FIRST To lastRow
        If Fold(CStr(wsC.Cells(row, 1).Value)) = "evet" And Fold(CStr(wsC.Cells(row, 2).Value)) = Fold(g) Then
            path = CStr(wsC.Cells(row, 9).Value)
            shName = CStr(wsC.Cells(row, 4).Value)
            Progress LX("okunuyor: ") & FileNameOf(path) & " / " & shName
            errMsg = ""
            Set wb2 = Nothing
            Set wb2 = OpenSource(path, wasOpen, errMsg)
            If wb2 Is Nothing Then
                AddReport wsR, reportRow, g, FileNameOf(path), shName, 0, 0, errMsg
            Else
                Set ws = SheetByName(wb2, shName)
                If IsTextFile(path) And ws Is Nothing Then Set ws = wb2.Worksheets(1)
                If ws Is Nothing Then
                    AddReport wsR, reportRow, g, FileNameOf(path), shName, 0, 0, LX(TX("Sayfa bulunamad\u0131."))
                Else
                    top = ReadUsed(ws, arr)
                    nSrc = nSrc + 1
                    srcs(nSrc) = arr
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
    Progress LX(TX("birle\u015Ftiriliyor: grup ")) & g
    CombineSources srcs, hdrs, files, sheetsIn, nSrc, dropTot, outData, names, nRows, nCols, statRead, statTot
    For i = 1 To nSrc
        AddReport wsR, reportRow, g, CStr(files(i)), CStr(sheetsIn(i)), statRead(i), statTot(i), ""
        srcs(i) = Empty
    Next i
    If nRows = 0 Then
        AddReport wsR, reportRow, g, "Grup", "", 0, 0, LX(TX("Veri sat\u0131r\u0131 kalmad\u0131."))
        Exit Sub
    End If

    ' Sutunlar: tip tespiti, donusturme, kullanici tercihleri
    Dim infos() As ColInfo, voteC As Long, voteD As Long, c As Long, idx As Long, force As Long
    ReDim infos(1 To nCols)
    GroupVotes outData, nRows, nCols, voteC, voteD
    For c = 1 To nCols
        Progress LX("temizleniyor: ") & names(c)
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

    If nKeep > MAX_ROWS Then Err.Raise 513, , "Grup " & g & LX(TX(" Excel sat\u0131r s\u0131n\u0131r\u0131n\u0131 a\u015F\u0131yor (")) & nKeep & LX(TX(" sat\u0131r)."))
    AddReport wsR, reportRow, g, LX(TX("Grup \u00F6zeti")), "", nKeep, 0, LX(TX("Filtreyle \u00E7\u0131kan: ")) & nFiltered & LX(". Yinelenen: ") & nDup & IIf(dropDup, LX(TX(" (\u00E7\u0131kar\u0131ld\u0131).")), LX(TX(" (tutuldu, istersen Otopano sayfas\u0131ndan \u00E7\u0131kar).")))
    For c = 1 To nCols
        If infos(c).MergedKeys > 0 Then AddReport wsR, reportRow, g, infos(c).Nm, "", 0, 0, infos(c).MergedKeys & LX(TX(" de\u011Ferin farkl\u0131 yaz\u0131mlar\u0131 birle\u015Fti."))
        If infos(c).Invalid > 0 Then AddReport wsR, reportRow, g, infos(c).Nm, "", 0, 0, infos(c).Invalid & LX(TX(" de\u011Fer okunamad\u0131, bo\u015F say\u0131ld\u0131."))
    Next c

    ' Yardimci donem sutunlari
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

    ' Cikti dizisi
    Dim out2 As Variant, o As Long, tc As Long
    tc = nCols + 2 + addCols
    ReDim out2(1 To nKeep + 1, 1 To tc)
    Dim labels() As String
    ReDim labels(1 To tc)
    For c = 1 To nCols
        labels(c) = names(c)
    Next c
    labels(nCols + 1) = UniqueLabel(LX("Kaynak Dosya"), labels, nCols)
    labels(nCols + 2) = UniqueLabel(LX("Kaynak Sayfa"), labels, nCols + 1)
    If addCols > 0 Then
        labels(nCols + 3) = UniqueLabel(LX(TX("Y\u0131l")), labels, nCols + 2)
        labels(nCols + 4) = UniqueLabel(TX("D\u00F6nem"), labels, nCols + 3)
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
                    wsD.Columns(c).NumberFormat = "dd.mm.yyyy"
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
    rng.Value = out2
    If nKeep > 0 Then
        Set lo = wsD.ListObjects.Add(1, rng, , 1)
        lo.Name = "tbl" & sg
        On Error Resume Next
        lo.TableStyle = "TableStyleLight1"
        wsD.Rows(1).Font.Bold = True
        wsD.Range(wsD.Cells(1, 1), wsD.Cells(1, tc)).EntireColumn.AutoFit
        On Error GoTo 0
    End If

    ' Sutunlar sayfasi
    For c = 1 To nCols
        wsS.Cells(colRow, 1).Value = "'" & g
        wsS.Cells(colRow, 2).Value = "'" & names(c)
        wsS.Cells(colRow, 3).Value = KindName(infos(c).Kind)
        wsS.Cells(colRow, 4).Value = IIf(infos(c).Kind = K_NUM, IIf(infos(c).AggSum, LX("Toplam"), LX("Ortalama")), "")
        wsS.Cells(colRow, 5).Value = (nRows - infos(c).Missing - infos(c).Invalid) / nRows
        wsS.Cells(colRow, 5).NumberFormat = "0%"
        wsS.Cells(colRow, 6).Value = infos(c).Invalid
        wsS.Cells(colRow, 7).Value = infos(c).Uniq
        wsS.Cells(colRow, 8).Value = KindName(infos(c).AutoKind)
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
                    AddReport wsR, reportRow, g, "Filtre", "", 0, 0, nm & LX(TX(" s\u00FCtunu bu grupta yok, filtre atland\u0131."))
                End If
            End If
        End If
    Next r
End Sub


Private Sub FinishColumnsSheet(ByVal wb As Object, ByVal wsS As Object, ByVal lastRow As Long)
    Dim wsL As Object, i As Long, kinds As Variant
    On Error Resume Next
    Set wsL = SheetByName(wb, SH_LISTS)
    kinds = Array(TX("Say\u0131"), LX("Tarih"), LX("Kategori"), LX("Metin"), LX("Kimlik"))
    For i = 0 To 4
        wsL.Cells(i + 1, 4).Value = kinds(i)
    Next i
    wsL.Range("E1").Value = LX("Toplam")
    wsL.Range("E2").Value = LX("Ortalama")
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


' ---------- 3. adim: Pano ----------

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
            Progress LX("pano kuruluyor: grup ") & order(i)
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
                    ' Once deger (buyukluk, asagida), baslik yalniz +3 ipucu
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

    ' KPI satiri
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
    cap = LX(TX("Kay\u0131t say\u0131s\u0131"))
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
        m1Cap = LX(TX("Kay\u0131t say\u0131s\u0131"))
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
        AddPivotChart wsP, pt, 4, leftX, chartTop, wide, cH, m1Cap & LX(TX(", d\u00F6nem baz\u0131nda")), False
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
            AddPivotChart wsP, pt, 4, leftX, chartTop, wide, cH, m1Cap & ", " & dNames(d1) & TX(" baz\u0131nda"), True
            chartTop = chartTop + cH + 8
        End If
    End If

    ' Kirilim cubuklari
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
        AddPivotChart wsP, pt, 57, leftX + col2 * (cW + 8), chartTop, cW, cH, m1Cap & ", " & dNames(i) & TX(" baz\u0131nda"), False
        drawn = drawn + 1
        col2 = col2 + 1
        If col2 = 2 Then
            col2 = 0
            chartTop = chartTop + cH + 8
        End If
    Next i

    ' Ikinci olcu
    If hasDate And nM >= 2 Then
        Dim cap2 As String
        cap2 = AggCaption(mSum(2), mNames(2))
        Set pt = NewPivot(pc, wsH, nextCol, "ptT2" & sg, 3)
        nPt = nPt + 1
        Set pts(nPt) = pt
        pt.PivotFields(donemName).Orientation = 1
        AddValue pt, mNames(2), mSum(2), cap2, MeasureFormat(wsD, lo, mNames(2))
        AddPivotChart wsP, pt, 4, leftX + col2 * (cW + 8), chartTop, cW, cH, cap2 & LX(TX(", d\u00F6nem baz\u0131nda")), False
        col2 = col2 + 1
        If col2 = 2 Then
            col2 = 0
            chartTop = chartTop + cH + 8
        End If
    End If
    If col2 <> 0 Then chartTop = chartTop + cH + 8

    ' Isi tablosu (iki kategori)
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
        wsP.Cells(heatRow, 4).Value = m1Cap & ", " & dNames(h1) & " ve " & dNames(h2)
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

    ' Dilimleyiciler: panodaki istege bagli filtreler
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
        AggCaption = LX("Toplam ") & nm
    Else
        AggCaption = LX("Ortalama ") & nm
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
    wsP.Range("D1").Value = LX("Pano: grup ") & g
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
    ' Eski surumde dilimleyici yoksa pano yine kullanilabilir
    mChartErrors = mChartErrors + 1
    Err.Clear
End Sub


' ---------- Serit ve menu ----------

Public Sub OtopanoRibbon(control As Object)
    Select Case control.ID
        Case "otopanoTara": Otopano_Tara
        Case "otopanoBirlestir": Otopano_BirlestirVePano
        Case "otopanoPano": Otopano_Pano
    End Select
End Sub


Private Function TempFolder() As String
    Dim s As String
    s = Environ$("TEMP")
    If Len(s) = 0 Then s = Environ$("TMP")
    If Len(s) = 0 Then s = CurDir$
    If Right$(s, 1) <> Application.PathSeparator Then s = s & Application.PathSeparator
    TempFolder = s
End Function


Private Sub AddMenuItem(ByVal m As Object, ByVal cap As String, ByVal act As String)
    Dim b As Object
    Set b = m.Controls.Add(Type:=1, Temporary:=True)
    b.Caption = cap
    b.OnAction = act
    b.Style = 2
End Sub


' ---------- Soru pencereleri ----------

Private Function AskCellUI(ByVal prompt As String) As Object
    ' Vazgecilirse Nothing doner
    Dim r As Object
    On Error Resume Next
    Set r = Application.InputBox(prompt:=prompt, Title:="Otopano", Type:=8)
    On Error GoTo 0
    If r Is Nothing Then Exit Function
    Set AskCellUI = r.Cells(1, 1)
End Function


Private Function AskTextUI(ByVal prompt As String, ByVal defaultText As String, ByRef answer As String) As Boolean
    Dim v As Variant
    ' Uzun listeler icin VBA kutusu: 1024 karaktere kadar gosterir
    If Len(prompt) > 240 Then
        v = VBA.InputBox(Left$(prompt, 1020), "Otopano", defaultText)
        If Len(v) = 0 Then Exit Function
    Else
        v = Application.InputBox(prompt:=prompt, Title:="Otopano", Default:=defaultText, Type:=2)
        If VarType(v) = vbBoolean Then Exit Function
    End If
    answer = CStr(v)
    AskTextUI = True
End Function


Private Function AskYesUI(ByVal prompt As String) As Boolean
    AskYesUI = (MsgBox(prompt, vbYesNo + vbQuestion, "Otopano") = vbYes)
End Function


' Sutun secimi: kayitta sutun adiyla yazilir, senaryoda sutun adiyla bulunur
Private Function PickCell(ByVal prompt As String) As Object
    Dim c As Object
    If mReplay Then
        Set PickCell = ReplayPick(prompt)
        Exit Function
    End If
    Set c = AskCellUI(prompt)
    If Not c Is Nothing Then LogLine "P" & vbTab & SheetToken(c) & vbTab & EncodeU(HeaderOfCell(c)) & vbTab & c.Address
    Set PickCell = c
End Function


' Belirli hucre secimi (tek sonuc): adresle kaydedilir
Private Function PickExact(ByVal prompt As String) As Object
    Dim c As Object, it As Variant, ws As Object
    If mReplay Then
        it = NextItem("A")
        If mRepAbort Then Exit Function
        Set ws = FindSheet(CStr(it(1)))
        If ws Is Nothing Then Set ws = mRepWs
        Set PickExact = ws.Range(CStr(it(2)))
        Exit Function
    End If
    Set c = AskCellUI(prompt)
    If Not c Is Nothing Then LogLine "A" & vbTab & SheetToken(c) & vbTab & c.Address
    Set PickExact = c
End Function


Private Function AskText(ByVal prompt As String, ByVal defaultText As String, ByRef answer As String) As Boolean
    Dim it As Variant
    If mReplay Then
        it = NextItem("T")
        If mRepAbort Then Exit Function
        answer = TX(CStr(it(1)))
        ' Baskasindan gelen senaryo hucreye keyfi formul yazamasin: yalnizca =C2 gibi basvuru
        If Left$(answer, 1) = "=" And Not IsSimpleRef(Mid$(answer, 2)) Then
            mRepNotes = mRepNotes & LX(TX("G\u00FCvenlik nedeniyle atland\u0131: ")) & answer & vbCrLf
            mRepAbort = True
            Exit Function
        End If
        AskText = True
        Exit Function
    End If
    If AskTextUI(prompt, defaultText, answer) Then
        LogLine "T" & vbTab & EncodeU(answer)
        AskText = True
    End If
End Function


Public Function IsSimpleRef(ByVal s As String) As Boolean
    Dim i As Long, ch As String, seenDigit As Boolean, seenLetter As Boolean, t As String
    t = UCase$(Replace(s, "$", ""))
    If Len(t) < 2 Or Len(t) > 8 Then Exit Function
    For i = 1 To Len(t)
        ch = Mid$(t, i, 1)
        If ch >= "A" And ch <= "Z" Then
            If seenDigit Then Exit Function
            seenLetter = True
        ElseIf ch >= "0" And ch <= "9" Then
            seenDigit = True
        Else
            Exit Function
        End If
    Next i
    IsSimpleRef = seenLetter And seenDigit
End Function


Private Function AskYes(ByVal prompt As String) As Boolean
    Dim it As Variant
    If mReplay Then
        it = NextItem("Y")
        If mRepAbort Then Exit Function
        AskYes = (CStr(it(1)) = "1")
        Exit Function
    End If
    AskYes = AskYesUI(prompt)
    LogLine "Y" & vbTab & IIf(AskYes, "1", "0")
End Function


Private Sub Say(ByVal prompt As String)
    If mReplay Then
        mRepNotes = mRepNotes & prompt & vbCrLf
    Else
        MsgBox prompt, vbInformation, "Otopano"
    End If
End Sub


' ---------- Formul parcalari (Excel'e dokunmaz) ----------

Private Function IsDigitsOnly(ByVal s As String) As Boolean
    Dim i As Long, c As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If c < 48 Or c > 57 Then Exit Function
    Next i
    IsDigitsOnly = True
End Function


' Yazilan sayiyi formul bicimine cevirir (12,5 -> 12.5). Sayi degilse bos doner.
Public Function NumberLiteral(ByVal s As String) As String
    Dim t As String, neg As Boolean, pct As Boolean, c As Long, d As Long, whole As String, frac As String, p As Long
    t = Trim$(s)
    If Left$(t, 1) = "%" Then
        pct = True
        t = Mid$(t, 2)
    ElseIf Right$(t, 1) = "%" Then
        pct = True
        t = Left$(t, Len(t) - 1)
    End If
    If Left$(t, 1) = "-" Then
        neg = True
        t = Mid$(t, 2)
    End If
    If Len(t) = 0 Then Exit Function
    If Len(t) > 1 And Left$(t, 1) = "0" And IsDigitsOnly(t) Then Exit Function
    c = Len(t) - Len(Replace(t, ",", ""))
    d = Len(t) - Len(Replace(t, ".", ""))
    If c > 0 And d > 0 Then
        If InStrRev(t, ",") > InStrRev(t, ".") Then
            t = Replace(t, ".", "")
            t = Replace(t, ",", ".")
        Else
            t = Replace(t, ",", "")
        End If
    ElseIf c = 1 Then
        t = Replace(t, ",", ".")
    ElseIf c > 1 Then
        t = Replace(t, ",", "")
    ElseIf d > 1 Then
        t = Replace(t, ".", "")
    ElseIf d = 1 Then
        p = InStr(t, ".")
        If Len(t) - p = 3 And p >= 2 And p <= 4 And Left$(t, 1) <> "0" Then t = Replace(t, ".", "")
    End If
    p = InStr(t, ".")
    If p > 0 Then
        whole = Left$(t, p - 1)
        frac = Mid$(t, p + 1)
        If Len(whole) = 0 Then whole = "0"
        If Not IsDigitsOnly(whole) Or Not IsDigitsOnly(frac) Then Exit Function
    ElseIf Not IsDigitsOnly(t) Then
        Exit Function
    End If
    If neg Then t = "-" & t
    If pct Then t = t & "/100"
    NumberLiteral = t
End Function


' gg.aa.yyyy yazildiysa DATE(...) doner, degilse bos
Public Function DateLiteral(ByVal s As String) As String
    Dim p As Variant, t As String
    t = Replace(Replace(Trim$(s), "/", "."), "-", ".")
    p = Split(t, ".")
    If UBound(p) <> 2 Then Exit Function
    If Not (IsDigitsOnly(CStr(p(0))) And IsDigitsOnly(CStr(p(1))) And IsDigitsOnly(CStr(p(2)))) Then Exit Function
    If Len(p(0)) = 4 Then
        If CLng(p(1)) < 1 Or CLng(p(1)) > 12 Or CLng(p(2)) < 1 Or CLng(p(2)) > 31 Then Exit Function
        DateLiteral = "DATE(" & CLng(p(0)) & "," & CLng(p(1)) & "," & CLng(p(2)) & ")"
    ElseIf Len(p(2)) = 4 Then
        If CLng(p(1)) < 1 Or CLng(p(1)) > 12 Or CLng(p(0)) < 1 Or CLng(p(0)) > 31 Then Exit Function
        DateLiteral = "DATE(" & CLng(p(2)) & "," & CLng(p(1)) & "," & CLng(p(0)) & ")"
    End If
End Function


Public Function QuoteText(ByVal s As String) As String
    QuoteText = """" & Replace(s, """", """""") & """"
End Function


' Kullanicinin yazdigini formul parcasina cevirir: =B2 basvuru, sayi, tarih veya metin
Public Function Lit(ByVal s As String) As String
    Dim n As String
    If Left$(s, 1) = "=" And Len(s) > 1 Then
        Lit = Mid$(s, 2)
        Exit Function
    End If
    n = DateLiteral(s)
    If Len(n) > 0 Then
        Lit = n
        Exit Function
    End If
    n = NumberLiteral(s)
    If Len(n) > 0 Then
        Lit = n
        Exit Function
    End If
    Lit = QuoteText(s)
End Function


' ETOPLA olcutu: sayi veya aynen metin (>100, Ege* gibi)
Public Function CriteriaLit(ByVal s As String) As String
    Dim n As String
    If Left$(s, 1) = "=" And Len(s) > 1 Then
        CriteriaLit = Mid$(s, 2)
        Exit Function
    End If
    n = DateLiteral(s)
    If Len(n) > 0 Then
        CriteriaLit = n
        Exit Function
    End If
    n = NumberLiteral(s)
    If Len(n) > 0 Then
        CriteriaLit = n
    Else
        CriteriaLit = QuoteText(s)
    End If
End Function


Public Function CondText(ByVal ref As String, ByVal op As Long, ByVal raw As String) As String
    Select Case op
        Case 1: CondText = ref & "=" & Lit(raw)
        Case 2: CondText = ref & "<>" & Lit(raw)
        Case 3: CondText = ref & ">" & Lit(raw)
        Case 4: CondText = ref & ">=" & Lit(raw)
        Case 5: CondText = ref & "<" & Lit(raw)
        Case 6: CondText = ref & "<=" & Lit(raw)
        Case 7: CondText = "ISNUMBER(SEARCH(" & Lit(raw) & "," & ref & "))"
        Case 8: CondText = ref & "="""""
        Case 9: CondText = ref & "<>"""""
    End Select
End Function


Public Function FLookup(ByVal key As String, ByVal tableRef As String, ByVal idx As Long, ByVal fallback As String) As String
    Dim f As String
    f = "VLOOKUP(" & key & "," & tableRef & "," & idx & ",FALSE)"
    If Len(fallback) > 0 Then f = "IFERROR(" & f & "," & Lit(fallback) & ")"
    FLookup = "=" & f
End Function


Public Function FIndexMatch(ByVal key As String, ByVal keyRef As String, ByVal retRef As String, ByVal fallback As String) As String
    Dim f As String
    f = "INDEX(" & retRef & ",MATCH(" & key & "," & keyRef & ",0))"
    If Len(fallback) > 0 Then f = "IFERROR(" & f & "," & Lit(fallback) & ")"
    FIndexMatch = "=" & f
End Function


Public Function WrapIfError(ByVal formula As String, ByVal fallback As String) As String
    If Left$(UCase$(formula), 9) = "=IFERROR(" Then
        WrapIfError = formula
    Else
        WrapIfError = "=IFERROR(" & Mid$(formula, 2) & "," & Lit(fallback) & ")"
    End If
End Function


' ---------- Tablo tanima ----------

Private Function GetTable(ByRef t As TableCtx) As Boolean
    Dim region As Object, c As Long, nText As Long, nFill As Long, nRowsNow As Long, v As Variant, nNext As Long
    If TypeName(Application.ActiveSheet) <> "Worksheet" Then
        Say LX(TX("\u00D6nce bir \u00E7al\u0131\u015Fma sayfas\u0131 a\u00E7."))
        Exit Function
    End If
    If Right$(Application.ActiveSheet.Name, 6) = " hesap" Then
        Say LX(TX("Bu bir hesap sayfas\u0131. \u00D6nce ana tablonun bulundu\u011Fu sayfaya d\u00F6n."))
        Exit Function
    End If
    Set region = Application.ActiveCell.CurrentRegion
    If Application.WorksheetFunction.CountA(region) = 0 Then
        ' Bos bir hucredeyse sayfadaki tabloya kendisi gider
        If Application.WorksheetFunction.CountA(Application.ActiveSheet.UsedRange) = 0 Then
            Say LX(TX("Bu sayfada veri yok. \u00D6nce tablonun bulundu\u011Fu sayfay\u0131 a\u00E7."))
            Exit Function
        End If
        Dim firstHit As Object
        For Each firstHit In Application.ActiveSheet.UsedRange.Cells
            If Not IsEmpty(firstHit.Value) Then Exit For
        Next firstHit
        firstHit.Select
        Set region = firstHit.CurrentRegion
    End If
    nRowsNow = region.Rows.Count
    Set t.ws = Application.ActiveSheet
    t.firstCol = region.Column
    t.lastCol = region.Column + region.Columns.Count - 1
    t.lastRow = region.Row + nRowsNow - 1
    For c = 1 To region.Columns.Count
        v = region.Cells(1, c).Value
        If Not IsError(v) Then
            If Not IsEmpty(v) Then
                nFill = nFill + 1
                If VarType(v) = vbString Then nText = nText + 1
            End If
        End If
    Next c
    If nFill > 0 And nText >= nFill * 0.6 And nRowsNow > 1 Then
        t.hdrRow = region.Row
        t.firstRow = region.Row + 1
    Else
        t.hdrRow = 0
        t.firstRow = region.Row
    End If
    c = t.lastCol + 1
    Do
        nNext = Application.WorksheetFunction.CountA(t.ws.Range(t.ws.Cells(region.Row, c), t.ws.Cells(t.lastRow, c)))
        If nNext = 0 Then Exit Do
        c = c + 1
    Loop
    t.destCol = c
    Set t.outWs = t.ws
    t.prefix = ""
    t.identFirst = False
    If mOutMode = "sheet" Then PrepareOutSheet t, region
    GetTable = True
End Function


' Ayri sayfa: ana tabloyla ayni satir numaralari, A sutununda satir etiketi
Private Sub PrepareOutSheet(ByRef t As TableCtx, ByVal region As Object)
    Dim nm As String, sh As Object, top As Long, c As Long
    nm = OutSheetName(t.ws.Name)
    Set sh = FindInBook(t.ws, nm)
    If sh Is Nothing Then
        Set sh = t.ws.Parent.Worksheets.Add(After:=t.ws)
        sh.Name = nm
        t.ws.Activate
    End If
    Set t.outWs = sh
    t.prefix = "'" & Replace(t.ws.Name, "'", "''") & "'!"
    If t.hdrRow > 0 Then top = t.hdrRow Else top = t.firstRow
    c = 1
    Do While Len(CStr(sh.Cells(top, c).Formula)) > 0
        c = c + 1
    Loop
    t.destCol = c
    If c = 1 Then
        t.identFirst = True
        t.destCol = 2
        If t.hdrRow > 0 Then sh.Cells(t.hdrRow, 1).Value = CStr(t.ws.Cells(t.hdrRow, t.firstCol).Text)
        With sh.Range(sh.Cells(t.firstRow, 1), sh.Cells(t.lastRow, 1))
            .Cells(1, 1).Formula = "=" & t.prefix & "$" & ColLetters(t.firstCol) & t.firstRow
            If .Cells.Count > 1 Then .FillDown
        End With
    End If
End Sub


Private Function OutSheetName(ByVal baseName As String) As String
    OutSheetName = Left$(baseName, 24) & " hesap"
End Function


Private Function FindInBook(ByVal anySheet As Object, ByVal nm As String) As Object
    Dim w As Object
    For Each w In anySheet.Parent.Worksheets
        If StrComp(w.Name, nm, vbTextCompare) = 0 Then
            Set FindInBook = w
            Exit Function
        End If
    Next w
End Function


' Ayni satirdaki hucre basvurusu: $B2. 10000 ustu sutunlar hesap sayfasindadir.
Private Function RowRef(ByRef t As TableCtx, ByVal col As Long) As String
    If col > 10000 Then
        RowRef = "$" & ColLetters(col - 10000) & t.firstRow
    Else
        RowRef = t.prefix & "$" & ColLetters(col) & t.firstRow
    End If
End Function


Public Function ColLetters(ByVal col As Long) As String
    Dim n As Long, r As String
    n = col
    Do While n > 0
        r = Chr$(65 + (n - 1) Mod 26) & r
        n = (n - 1) \ 26
    Loop
    ColLetters = r
End Function


Private Function Qualified(ByVal rng As Object, ByVal home As Object) As String
    If rng.Worksheet.Name = home.Name And rng.Worksheet.Parent.Name = home.Parent.Name Then
        Qualified = rng.Address
    ElseIf rng.Worksheet.Parent.Name = home.Parent.Name Then
        Qualified = "'" & Replace(rng.Worksheet.Name, "'", "''") & "'!" & rng.Address
    Else
        Qualified = rng.Address(External:=True)
    End If
End Function


' Sutunun tamami tek tablodan olusuyorsa tum sutun kullanilir; yeni satirlar otomatik girer
Private Function ColumnIsClean(ByVal cell As Object) As Boolean
    Dim ws As Object, region As Object, inside As Double, total As Double
    Set ws = cell.Worksheet
    Set region = cell.CurrentRegion
    total = Application.WorksheetFunction.CountA(ws.Columns(cell.Column))
    inside = Application.WorksheetFunction.CountA(ws.Range(ws.Cells(region.Row, cell.Column), ws.Cells(region.Row + region.Rows.Count - 1, cell.Column)))
    ColumnIsClean = (total = inside)
End Function


' Baslik haric veri araliginin satirlari
Private Sub DataRows(ByVal cell As Object, ByRef r1 As Long, ByRef r2 As Long)
    Dim region As Object
    Set region = cell.CurrentRegion
    r1 = region.Row
    r2 = region.Row + region.Rows.Count - 1
    If VarType(region.Cells(1, cell.Column - region.Column + 1).Value) = vbString And r2 > r1 Then r1 = r1 + 1
End Sub


Private Function SpanRef(ByVal ws As Object, ByVal c1 As Long, ByVal c2 As Long, ByVal whole As Boolean, ByVal r1 As Long, ByVal r2 As Long, ByVal home As Object) As String
    If whole Then
        SpanRef = Qualified(ws.Range(ws.Columns(c1), ws.Columns(c2)), home)
    Else
        SpanRef = Qualified(ws.Range(ws.Cells(r1, c1), ws.Cells(r2, c2)), home)
    End If
End Function


' ---------- Yazma ve geri alma ----------

Private Sub SaveUndo(ByVal rng As Object)
    mFixN = 0
    mStepWrote = True
    Set mUndoSheet = rng.Worksheet
    mUndoAddr = rng.Address
    mUndoData = rng.Formula
    On Error Resume Next
    Application.OnUndo TX("Otopano i\u015Flemini geri al"), "'" & ThisWorkbook.Name & "'!Otoformul_GeriAl"
    On Error GoTo 0
End Sub


Public Sub Otoformul_GeriAl()
    Dim i As Long
    If mFixN > 0 Then
        On Error Resume Next
        For i = mFixN To 1 Step -1
            mFixCells(i).Formula = mFixOld(i)
        Next i
        mFixN = 0
        On Error GoTo 0
        Exit Sub
    End If
    If mUndoSheet Is Nothing Then Exit Sub
    On Error Resume Next
    mUndoSheet.Range(mUndoAddr).Formula = mUndoData
    Set mUndoSheet = Nothing
    On Error GoTo 0
End Sub


Private Function UniqueHeader(ByRef t As TableCtx, ByVal wanted As String) As String
    Dim c As Long, cand As String, k As Long, clash As Boolean
    cand = wanted
    k = 1
    If t.hdrRow = 0 Then
        UniqueHeader = cand
        Exit Function
    End If
    Do
        clash = False
        For c = 1 To t.destCol - 1
            If StrComp(CStr(t.outWs.Cells(t.hdrRow, c).Text), cand, vbTextCompare) = 0 Then
                clash = True
                Exit For
            End If
        Next c
        If Not clash Then Exit Do
        k = k + 1
        cand = wanted & " " & k
    Loop
    UniqueHeader = cand
End Function


' Yeni sutun acar, formulu tum satirlara yazar, kac satirda hata ciktigini dondurur
Private Function NewColumn(ByRef t As TableCtx, ByVal header As String, ByVal formula As String, ByVal numFmt As String, ByRef target As Object) As Long
    Dim top As Long, whole As Object, cellH As Object, v As Variant, r As Long, errs As Long
    If t.hdrRow > 0 Then top = t.hdrRow Else top = t.firstRow
    Set whole = t.outWs.Range(t.outWs.Cells(top, t.destCol), t.outWs.Cells(t.lastRow, t.destCol))
    SaveUndo whole
    If t.hdrRow > 0 Then
        Set cellH = t.outWs.Cells(t.hdrRow, t.destCol)
        cellH.Value = UniqueHeader(t, header)
        On Error Resume Next
        cellH.Font.Bold = t.ws.Cells(t.hdrRow, t.lastCol).Font.Bold
        cellH.Interior.Color = t.ws.Cells(t.hdrRow, t.lastCol).Interior.Color
        cellH.Font.Color = t.ws.Cells(t.hdrRow, t.lastCol).Font.Color
        On Error GoTo 0
    End If
    Set target = t.outWs.Range(t.outWs.Cells(t.firstRow, t.destCol), t.outWs.Cells(t.lastRow, t.destCol))
    target.Cells(1, 1).Formula = formula
    If target.Cells.Count > 1 Then target.FillDown
    If Len(numFmt) > 0 Then target.NumberFormat = numFmt
    On Error Resume Next
    t.outWs.Columns(t.destCol).AutoFit
    If t.identFirst Then t.outWs.Columns(1).AutoFit
    Application.Calculate
    If t.outWs.Name = t.ws.Name Then target.Select
    On Error GoTo 0
    errs = CountErrors(target)
    NewColumn = errs
End Function


Private Function CountErrors(ByVal rng As Object) As Long
    Dim v As Variant, r As Long
    If rng.Cells.Count = 1 Then
        If IsError(rng.Value) Then CountErrors = 1
        Exit Function
    End If
    v = rng.Value
    For r = 1 To UBound(v, 1)
        If IsError(v(r, 1)) Then CountErrors = CountErrors + 1
    Next r
End Function


Private Sub Finish(ByVal errs As Long, ByVal header As String)
    On Error Resume Next
    Application.StatusBar = "Otopano: " & header & LX(TX(" yaz\u0131ld\u0131. Geri almak i\u00E7in Ctrl+Z."))
    On Error GoTo 0
    If errs > 0 Then Say errs & LX(TX(" sat\u0131rda hata \u00E7\u0131kt\u0131. S\u00FCtundaki de\u011Ferleri kontrol et. Ctrl+Z ile geri alabilirsin."))
End Sub


Private Sub Oops()
    Dim m As String
    m = OopsText(Err.Number, Err.Description)
    Err.Clear
    MsgBox m, vbExclamation, "Otopano"
End Sub


' Excel'in ham (cogu zaman Ingilizce) hata iletisi yerine ne oldugunu ve ne yapilacagini soyler.
' Korumali sayfa en sik neden: Excel ileti metni dile gore degistigi icin once sayfanin kendisine bakilir.
Private Function OopsText(ByVal num As Long, ByVal desc As String) As String
    Dim prot As Boolean
    On Error Resume Next
    prot = ActiveSheet.ProtectContents
    On Error GoTo 0
    If prot Or InStr(1, desc, "protect", vbTextCompare) > 0 Or InStr(1, desc, "korumal", vbTextCompare) > 0 Then
        OopsText = T2(TX("Bu sayfa korumal\u0131 oldu\u011Fu i\u00E7in de\u011Fi\u015Ftirilemedi.") & vbCrLf & TX("Otopano'nun \u00F6zet sayfas\u0131ysa veri sayfas\u0131na ge\u00E7ip yeniden dene. Kendi sayfansa G\u00F6zden Ge\u00E7ir > Sayfa Korumas\u0131n\u0131 Kald\u0131r ile korumay\u0131 kald\u0131r\u0131p yeniden dene."), "This sheet is protected, so it could not be changed." & vbCrLf & "If it is an Otopano summary sheet, go to the data sheet and try again. If it is your own sheet, use Review > Unprotect Sheet and try again.")
    Else
        OopsText = T2(TX("\u0130\u015Flem yap\u0131lamad\u0131. Birle\u015Ftirilmi\u015F h\u00FCcreler, filtre ya da bozuk bir h\u00FCcre olabilir."), "The action could not be completed. There may be merged cells, a filter or a broken cell.") & vbCrLf & T2("Excel'in iletisi: ", "Excel's message: ") & desc & " (" & num & ")"
    End If
End Function


Private Function HeaderOf(ByRef t As TableCtx, ByVal col As Long) As String
    If col > 10000 Then
        If t.hdrRow > 0 Then HeaderOf = CStr(t.outWs.Cells(t.hdrRow, col - 10000).Text)
        If Len(HeaderOf) = 0 Then HeaderOf = ColLetters(col - 10000) & LX(TX(" s\u00FCtunu"))
        Exit Function
    End If
    If t.hdrRow > 0 Then HeaderOf = CStr(t.ws.Cells(t.hdrRow, col).Text)
    If Len(HeaderOf) = 0 Then HeaderOf = ColLetters(col) & LX(TX(" s\u00FCtunu"))
End Function


' ---------- Tek sutundan formul: aktif hucrenin sutunu kullanilir ----------

' {x} yerine ayni satirdaki hucre gelir, {col} yerine sutunun sabit araligi
Private Sub ColumnFormula(ByVal tpl As String, ByVal headerFmt As String, ByVal numFmt As String)
    Dim t As TableCtx, col As Long, f As String, target As Object, h As String, errs As Long, colRange As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    colRange = t.prefix & "$" & ColLetters(col) & "$" & t.firstRow & ":$" & ColLetters(col) & "$" & t.lastRow
    f = "=" & Replace(Replace(tpl, "{x}", RowRef(t, col)), "{col}", colRange)
    h = Replace(LX(headerFmt), "{h}", HeaderOf(t, col))
    errs = NewColumn(t, h, f, numFmt, target)
    Finish errs, h
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_Kirp()
    BeginStep "F_Kirp"
    Do_F_Kirp
    EndStep
End Sub


Private Sub Do_F_Kirp()
    ColumnFormula "TRIM({x})", "{h} (temiz)", ""
End Sub

Public Sub F_Buyuk()
    BeginStep "F_Buyuk"
    Do_F_Buyuk
    EndStep
End Sub

Private Sub Do_F_Buyuk()
    ColumnFormula "UPPER({x})", TX("{h} (B\u00DCY\u00DCK)"), ""
End Sub

Public Sub F_Kucuk()
    BeginStep "F_Kucuk"
    Do_F_Kucuk
    EndStep
End Sub

Private Sub Do_F_Kucuk()
    ColumnFormula "LOWER({x})", TX("{h} (k\u00FC\u00E7\u00FCk)"), ""
End Sub

Public Sub F_Yazim()
    BeginStep "F_Yazim"
    Do_F_Yazim
    EndStep
End Sub

Private Sub Do_F_Yazim()
    ColumnFormula "PROPER({x})", TX("{h} (d\u00FCzg\u00FCn)"), ""
End Sub

Public Sub F_Uzunluk()
    BeginStep "F_Uzunluk"
    Do_F_Uzunluk
    EndStep
End Sub

Private Sub Do_F_Uzunluk()
    ColumnFormula "LEN({x})", "{h} uzunluk", "0"
End Sub

Public Sub F_SayiyaCevir()
    BeginStep "F_SayiyaCevir"
    Do_F_SayiyaCevir
    EndStep
End Sub

Private Sub Do_F_SayiyaCevir()
    ColumnFormula "VALUE(TRIM({x}))", TX("{h} (say\u0131)"), ""
End Sub

Public Sub F_Yil()
    BeginStep "F_Yil"
    Do_F_Yil
    EndStep
End Sub

Private Sub Do_F_Yil()
    ColumnFormula "YEAR({x})", TX("{h} y\u0131l"), "0"
End Sub

Public Sub F_Ay()
    BeginStep "F_Ay"
    Do_F_Ay
    EndStep
End Sub

Private Sub Do_F_Ay()
    ColumnFormula "MONTH({x})", "{h} ay", "0"
End Sub

Public Sub F_Gun()
    BeginStep "F_Gun"
    Do_F_Gun
    EndStep
End Sub

Private Sub Do_F_Gun()
    ColumnFormula "DAY({x})", TX("{h} g\u00FCn"), "0"
End Sub

Public Sub F_BugunFark()
    BeginStep "F_BugunFark"
    Do_F_BugunFark
    EndStep
End Sub

Private Sub Do_F_BugunFark()
    ColumnFormula "TODAY()-{x}", TX("{h} \u00FCzerinden ge\u00E7en g\u00FCn"), "0"
End Sub

Public Sub F_Pay()
    BeginStep "F_Pay"
    Do_F_Pay
    EndStep
End Sub

Private Sub Do_F_Pay()
    ColumnFormula "{x}/SUM({col})", TX("{h} pay\u0131"), "0.0%"
End Sub

Public Sub F_Sira()
    BeginStep "F_Sira"
    Do_F_Sira
    EndStep
End Sub

Private Sub Do_F_Sira()
    ColumnFormula "RANK({x},{col},0)", TX("{h} s\u0131ras\u0131"), "0"
End Sub

Public Sub F_YurumeToplam()
    BeginStep "F_YurumeToplam"
    Do_F_YurumeToplam
    EndStep
End Sub


Private Sub Do_F_YurumeToplam()
    Dim t As TableCtx, col As Long, f As String, target As Object, h As String, L As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    L = ColLetters(col)
    f = "=SUM(" & t.prefix & "$" & L & "$" & t.firstRow & ":$" & L & t.firstRow & ")"
    h = HeaderOf(t, col) & LX(" birikimli")
    Finish NewColumn(t, h, f, "", target), h
    Exit Sub
Fail:
    Oops
End Sub


Private Sub ColumnWithNumber(ByVal tpl As String, ByVal prompt As String, ByVal defaultN As String, ByVal headerFmt As String)
    Dim n As String
    If Not AskText(prompt, defaultN, n) Then Exit Sub
    If Not IsDigitsOnly(n) Then
        Say LX(TX("Bir tam say\u0131 yaz."))
        Exit Sub
    End If
    ColumnFormula Replace(tpl, "{n}", n), Replace(LX(headerFmt), "{n}", n), ""
End Sub

Public Sub F_Yuvarla()
    BeginStep "F_Yuvarla"
    Do_F_Yuvarla
    EndStep
End Sub


Private Sub Do_F_Yuvarla()
    ColumnWithNumber "ROUND({x},{n})", LX(TX("Virg\u00FClden sonra ka\u00E7 basamak?")), "2", TX("{h} (yuvarlanm\u0131\u015F)")
End Sub

Public Sub F_Soldan()
    BeginStep "F_Soldan"
    Do_F_Soldan
    EndStep
End Sub

Private Sub Do_F_Soldan()
    ColumnWithNumber "LEFT({x},{n})", LX(TX("Soldan ka\u00E7 karakter?")), "3", "{h} ilk {n}"
End Sub

Public Sub F_Sagdan()
    BeginStep "F_Sagdan"
    Do_F_Sagdan
    EndStep
End Sub

Private Sub Do_F_Sagdan()
    ColumnWithNumber "RIGHT({x},{n})", LX(TX("Sa\u011Fdan ka\u00E7 karakter?")), "3", "{h} son {n}"
End Sub

Public Sub F_Parcaal()
    BeginStep "F_Parcaal"
    Do_F_Parcaal
    EndStep
End Sub


Private Sub Do_F_Parcaal()
    Dim s As String, n As String
    If Not AskText(LX(TX("Ka\u00E7\u0131nc\u0131 karakterden ba\u015Flas\u0131n?")), "1", s) Then Exit Sub
    If Not AskText(LX(TX("Ka\u00E7 karakter al\u0131ns\u0131n?")), "3", n) Then Exit Sub
    If Not IsDigitsOnly(s) Or Not IsDigitsOnly(n) Then
        Say LX(TX("Tam say\u0131 yaz."))
        Exit Sub
    End If
    ColumnFormula "MID({x}," & s & "," & n & ")", TX("{h} par\u00E7a"), ""
End Sub


' ---------- Iki sutunlu formuller ----------

Private Function PickSameSheet(ByRef t As TableCtx, ByVal prompt As String, ByRef col As Long) As Boolean
    Dim c As Object
    Set c = PickCell(prompt)
    If c Is Nothing Then Exit Function
    If c.Worksheet.Name = t.outWs.Name And t.outWs.Name <> t.ws.Name Then
        col = 10000 + c.Column
    ElseIf c.Worksheet.Name <> t.ws.Name Then
        Say LX(TX("Bu s\u00FCtun ayn\u0131 tabloda olmal\u0131."))
        Exit Function
    Else
        col = c.Column
    End If
    PickSameSheet = True
End Function

Public Sub F_YuzdeDegisim()
    BeginStep "F_YuzdeDegisim"
    Do_F_YuzdeDegisim
    EndStep
End Sub


Private Sub Do_F_YuzdeDegisim()
    Dim t As TableCtx, cNew As Long, cOld As Long, target As Object, f As String, h As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    cNew = Application.ActiveCell.Column
    If Not PickSameSheet(t, HeaderOf(t, cNew) & LX(TX(" yeni de\u011Fer kabul edildi. Eski de\u011Ferin s\u00FCtunundan bir h\u00FCcre se\u00E7.")), cOld) Then Exit Sub
    f = "=IF(" & RowRef(t, cOld) & "=0,""""," & RowRef(t, cNew) & "/" & RowRef(t, cOld) & "-1)"
    h = HeaderOf(t, cNew) & LX(TX(" de\u011Fi\u015Fim"))
    Finish NewColumn(t, h, f, "0.0%", target), h
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_TarihFarki()
    BeginStep "F_TarihFarki"
    Do_F_TarihFarki
    EndStep
End Sub


Private Sub Do_F_TarihFarki()
    Dim t As TableCtx, c1 As Long, c2 As Long, target As Object, f As String, h As String, unitNo As String, u As String, uName As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c1 = Application.ActiveCell.Column
    If Not PickSameSheet(t, HeaderOf(t, c1) & LX(TX(" ba\u015Flang\u0131\u00E7 kabul edildi. Biti\u015F tarihi s\u00FCtunundan bir h\u00FCcre se\u00E7.")), c2) Then Exit Sub
    If Not AskText(LX(TX("Sonu\u00E7 neyle verilsin?")) & vbCrLf & LX(TX("1 = G\u00FCn")) & vbCrLf & LX("2 = Ay") & vbCrLf & LX(TX("3 = Y\u0131l")), "1", unitNo) Then Exit Sub
    Select Case unitNo
        Case "2"
            u = "m"
            uName = "ay"
        Case "3"
            u = "y"
            uName = LX(TX("y\u0131l"))
        Case Else
            u = "d"
            uName = LX(TX("g\u00FCn"))
    End Select
    f = "=DATEDIF(" & RowRef(t, c1) & "," & RowRef(t, c2) & ",""" & u & """)"
    h = LX("Fark (") & uName & ")"
    Finish NewColumn(t, h, f, "0", target), h
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_Birlestir()
    BeginStep "F_Birlestir"
    Do_F_Birlestir
    EndStep
End Sub


Private Sub Do_F_Birlestir()
    Dim t As TableCtx, col As Long, sep As String, f As String, h As String, target As Object, parts As Long, more As Boolean
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    f = RowRef(t, col)
    h = HeaderOf(t, col)
    If Not AskText(LX(TX("De\u011Ferlerin aras\u0131na ne konsun? Bo\u015Fluk i\u00E7in bo\u015Fluk yaz, hi\u00E7bir \u015Fey istemezsen sil.")), " ", sep) Then Exit Sub
    more = True
    Do While more
        If Not PickSameSheet(t, LX(TX("Eklenecek s\u00FCtundan bir h\u00FCcre se\u00E7.")), col) Then Exit Do
        If Len(sep) > 0 Then f = f & "&" & QuoteText(sep)
        f = f & "&" & RowRef(t, col)
        h = h & " + " & HeaderOf(t, col)
        parts = parts + 1
        more = AskYes(LX(TX("Bir s\u00FCtun daha eklensin mi?")))
    Loop
    If parts = 0 Then Exit Sub
    Finish NewColumn(t, h, "=" & f, "", target), h
    Exit Sub
Fail:
    Oops
End Sub


' ---------- EGER ----------

Private Function AskCondition(ByRef t As TableCtx, ByVal col As Long, ByRef result As String) As Boolean
    Dim opText As String, raw As String, op As Long
    If Not AskText(HeaderOf(t, col) & LX(TX(" i\u00E7in ko\u015Ful:")) & vbCrLf & LX(TX("1 = E\u015Fittir")) & vbCrLf & LX(TX("2 = E\u015Fit de\u011Fil")) & vbCrLf & LX(TX("3 = B\u00FCy\u00FCkt\u00FCr")) & vbCrLf & LX(TX("4 = B\u00FCy\u00FCk veya e\u015Fit")) & vbCrLf & LX(TX("5 = K\u00FC\u00E7\u00FCkt\u00FCr")) & vbCrLf & LX(TX("6 = K\u00FC\u00E7\u00FCk veya e\u015Fit")) & vbCrLf & LX(TX("7 = \u0130\u00E7erir")) & vbCrLf & LX(TX("8 = Bo\u015F")) & vbCrLf & LX("9 = Dolu"), "3", opText) Then Exit Function
    If Not IsDigitsOnly(opText) Then
        Say LX(TX("1 ile 9 aras\u0131nda bir say\u0131 yaz."))
        Exit Function
    End If
    op = CLng(opText)
    If op < 1 Or op > 9 Then
        Say LX(TX("1 ile 9 aras\u0131nda bir say\u0131 yaz."))
        Exit Function
    End If
    If op <= 7 Then
        If Not AskText(LX(TX("Hangi de\u011Ferle kar\u015F\u0131la\u015Ft\u0131r\u0131ls\u0131n?")) & vbCrLf & LX(TX("Say\u0131, metin veya =C2 gibi h\u00FCcre yazabilirsin.")), "", raw) Then Exit Function
    End If
    result = CondText(RowRef(t, col), op, raw)
    AskCondition = True
End Function

Public Sub F_Eger()
    BeginStep "F_Eger"
    Do_F_Eger
    EndStep
End Sub


Private Sub Do_F_Eger()
    Dim t As TableCtx, col As Long, c1 As String, c2 As String, linkFn As String, ans As String, yesText As String, noText As String, h As String, f As String, target As Object
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    If Not AskCondition(t, col, c1) Then Exit Sub
    If AskYes(LX(TX("\u0130kinci bir ko\u015Ful eklensin mi?"))) Then
        If Not PickSameSheet(t, LX(TX("\u0130kinci ko\u015Fulun s\u00FCtunundan bir h\u00FCcre se\u00E7.")), col) Then Exit Sub
        If Not AskCondition(t, col, c2) Then Exit Sub
        If Not AskText(LX(TX("Ko\u015Fullar nas\u0131l ba\u011Flans\u0131n?")) & vbCrLf & LX(TX("1 = \u0130kisi de do\u011Fru olsun (VE)")) & vbCrLf & LX(TX("2 = Biri do\u011Fru olsun yeter (YADA)")), "1", ans) Then Exit Sub
        If ans = "2" Then linkFn = "OR" Else linkFn = "AND"
        c1 = linkFn & "(" & c1 & "," & c2 & ")"
    End If
    If Not AskText(LX(TX("Ko\u015Ful do\u011Fruysa ne yazs\u0131n?")), "Evet", yesText) Then Exit Sub
    If Not AskText(LX(TX("Ko\u015Ful yanl\u0131\u015Fsa ne yazs\u0131n?")), LX(TX("Hay\u0131r")), noText) Then Exit Sub
    If Not AskText(LX(TX("Yeni s\u00FCtunun ad\u0131?")), LX(TX("Sonu\u00E7")), h) Then Exit Sub
    f = "=IF(" & c1 & "," & Lit(yesText) & "," & Lit(noText) & ")"
    Finish NewColumn(t, h, f, "", target), h
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_EgerHata()
    BeginStep "F_EgerHata"
    Do_F_EgerHata
    EndStep
End Sub


Private Sub Do_F_EgerHata()
    Dim fb As String, rng As Object, c As Object, n As Long
    On Error GoTo Fail
    If TypeName(Application.Selection) <> "Range" Then Exit Sub
    Set rng = Application.Selection
    If Not AskText(LX(TX("Hata \u00E7\u0131kan yerde ne yazs\u0131n? Bo\u015F b\u0131rak\u0131rsan bo\u015F g\u00F6r\u00FCn\u00FCr.")), "", fb) Then Exit Sub
    If Len(fb) = 0 Then fb = "=" & """"""
    SaveUndo rng
    For Each c In rng.Cells
        If c.HasFormula Then
            c.Formula = WrapIfError(CStr(c.Formula), fb)
            n = n + 1
        End If
    Next c
    If n = 0 Then Say LX(TX("Se\u00E7ili h\u00FCcrelerde form\u00FCl yok."))
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_Duseyara()
    BeginStep "F_Duseyara"
    Do_F_Duseyara
    EndStep
End Sub


' ---------- DUSEYARA ----------

Private Sub Do_F_Duseyara()
    Dim t As TableCtx, keyCol As Long, cKey As Object, cRet As Object, fb As String, whole As Boolean, r1 As Long, r2 As Long, ws As Object
    Dim f As String, h As String, target As Object, errs As Long
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    keyCol = Application.ActiveCell.Column
    Set cKey = PickCell(HeaderOf(t, keyCol) & LX(TX(" aranacak. Bu de\u011Ferin bulundu\u011Fu listede, e\u015Fle\u015Fen s\u00FCtundan bir h\u00FCcre se\u00E7. Ba\u015Fka sayfa da olabilir.")))
    If cKey Is Nothing Then Exit Sub
    Set cRet = PickCell(LX(TX("Sonu\u00E7 olarak getirilecek s\u00FCtundan bir h\u00FCcre se\u00E7.")))
    If cRet Is Nothing Then Exit Sub
    If cRet.Worksheet.Name <> cKey.Worksheet.Name Or cRet.Worksheet.Parent.Name <> cKey.Worksheet.Parent.Name Then
        Say LX(TX("\u0130ki s\u00FCtun ayn\u0131 listede olmal\u0131."))
        Exit Sub
    End If
    If Not AskText(LX(TX("Bulunamazsa ne yazs\u0131n? Bo\u015F b\u0131rak\u0131rsan #YOK g\u00F6r\u00FCn\u00FCr ve ka\u00E7 sat\u0131r\u0131n e\u015Fle\u015Fmedi\u011Fini s\u00F6ylerim.")), "", fb) Then Exit Sub
    Set ws = cKey.Worksheet
    whole = ColumnIsClean(cKey) And ColumnIsClean(cRet)
    DataRows cKey, r1, r2
    If cRet.Column >= cKey.Column Then
        f = FLookup(RowRef(t, keyCol), SpanRef(ws, cKey.Column, cRet.Column, whole, r1, r2, t.outWs), cRet.Column - cKey.Column + 1, fb)
    Else
        ' Sonuc sutunu solda: DUSEYARA bunu yapamaz, INDIS+KACINCI yazilir
        f = FIndexMatch(RowRef(t, keyCol), SpanRef(ws, cKey.Column, cKey.Column, whole, r1, r2, t.outWs), SpanRef(ws, cRet.Column, cRet.Column, whole, r1, r2, t.outWs), fb)
    End If
    h = CStr(ws.Cells(cRet.CurrentRegion.Row, cRet.Column).Text)
    If Len(h) = 0 Then h = LX(TX("Sonu\u00E7"))
    errs = NewColumn(t, h, f, "", target)
    MismatchFlow t.ws.Range(t.ws.Cells(t.firstRow, keyCol), t.ws.Cells(t.lastRow, keyCol)), ws.Range(ws.Cells(r1, cKey.Column), ws.Cells(r2, cKey.Column)), h
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_EslesmeKontrol()
    BeginStep "F_EslesmeKontrol"
    Do_F_EslesmeKontrol
    EndStep
End Sub


Private Sub Do_F_EslesmeKontrol()
    Dim t As TableCtx, keyCol As Long, cKey As Object, r1 As Long, r2 As Long, ws As Object
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    keyCol = Application.ActiveCell.Column
    Set cKey = PickCell(HeaderOf(t, keyCol) & LX(TX(" kontrol edilecek. Kar\u015F\u0131la\u015Ft\u0131r\u0131lacak listede, e\u015Fle\u015Fen s\u00FCtundan bir h\u00FCcre se\u00E7. Ba\u015Fka sayfa da olabilir.")))
    If cKey Is Nothing Then Exit Sub
    Set ws = cKey.Worksheet
    DataRows cKey, r1, r2
    MismatchFlow t.ws.Range(t.ws.Cells(t.firstRow, keyCol), t.ws.Cells(t.lastRow, keyCol)), ws.Range(ws.Cells(r1, cKey.Column), ws.Cells(r2, cKey.Column)), ""
    Exit Sub
Fail:
    Oops
End Sub


' ---------- Eslesmeme teshisi (Excel'e dokunmaz) ----------

Public Function CleanInvisible(ByVal s As String) As String
    Dim r As String, codes As Variant, i As Long
    r = s
    codes = Array(160, 8239, 8201, 8194, 8195, 8203, 8204, 8205, 65279, 9, 10, 13)
    For i = 0 To UBound(codes)
        r = Replace(r, ChrW$(codes(i)), " ")
    Next i
    r = Trim$(r)
    Do While InStr(r, "  ") > 0
        r = Replace(r, "  ", " ")
    Loop
    CleanInvisible = r
End Function


Public Function FoldTr(ByVal s As String) As String
    Dim r As String
    r = CleanInvisible(s)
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
    FoldTr = LCase$(r)
End Function


Public Function AlnumOnly(ByVal s As String) As String
    Dim i As Long, ch As String, r As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr("abcdefghijklmnopqrstuvwxyz0123456789", ch) > 0 Then r = r & ch
    Next i
    AlnumOnly = r
End Function


Public Function DigitsIn(ByVal s As String) As String
    Dim i As Long, ch As String, r As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then r = r & ch
    Next i
    DigitsIn = r
End Function


' Harf ekleme, silme, degistirme ve yan yana harf yer degistirme sayisi
Public Function EditDistance(ByVal a As String, ByVal b As String, ByVal limit As Long) As Long
    Dim la As Long, lb As Long, i As Long, j As Long, cost As Long, best As Long, v As Long
    Dim d() As Long
    la = Len(a)
    lb = Len(b)
    If Abs(la - lb) > limit Then
        EditDistance = limit + 1
        Exit Function
    End If
    ReDim d(0 To la, 0 To lb)
    For i = 0 To la
        d(i, 0) = i
    Next i
    For j = 0 To lb
        d(0, j) = j
    Next j
    For i = 1 To la
        best = limit + 1
        For j = 1 To lb
            If Mid$(a, i, 1) = Mid$(b, j, 1) Then cost = 0 Else cost = 1
            v = d(i - 1, j) + 1
            If d(i, j - 1) + 1 < v Then v = d(i, j - 1) + 1
            If d(i - 1, j - 1) + cost < v Then v = d(i - 1, j - 1) + cost
            If i > 1 And j > 1 Then
                If Mid$(a, i, 1) = Mid$(b, j - 1, 1) And Mid$(a, i - 1, 1) = Mid$(b, j, 1) Then
                    If d(i - 2, j - 2) + 1 < v Then v = d(i - 2, j - 2) + 1
                End If
            End If
            d(i, j) = v
            If v < best Then best = v
        Next j
        If best > limit Then
            EditDistance = limit + 1
            Exit Function
        End If
    Next i
    EditDistance = d(la, lb)
End Function


Private Function TrScore(ByVal s As String) As Long
    Dim codes As Variant, i As Long, n As Long
    codes = Array(231, 287, 305, 246, 351, 252, 199, 286, 304, 214, 350, 220)
    For i = 0 To UBound(codes)
        If InStr(s, ChrW$(codes(i))) > 0 Then n = n + 1
    Next i
    TrScore = n * 2
    If s <> UCase$(s) And s <> LCase$(s) Then TrScore = TrScore + 1
End Function


Private Function SpaceProblem(ByVal s As String) As String
    Dim c As String
    c = CleanInvisible(s)
    If c = s Then Exit Function
    If Left$(s, 1) = " " And Right$(s, 1) = " " Then
        SpaceProblem = LX(TX("ba\u015F\u0131nda ve sonunda bo\u015Fluk var"))
    ElseIf Right$(s, 1) = " " Then
        SpaceProblem = LX(TX("sonunda bo\u015Fluk var"))
    ElseIf Left$(s, 1) = " " Then
        SpaceProblem = LX(TX("ba\u015F\u0131nda bo\u015Fluk var"))
    ElseIf Replace(s, "  ", " ") <> s Then
        SpaceProblem = LX(TX("i\u00E7inde fazladan bo\u015Fluk var"))
    Else
        SpaceProblem = LX(TX("g\u00F6r\u00FCnmez karakter var"))
    End If
End Function


Private Function CellPlain(ByVal v As Variant, ByRef isNum As Boolean) As String
    ' Bos veya hataliysa "" doner
    isNum = False
    If IsError(v) Or IsEmpty(v) Then Exit Function
    Select Case VarType(v)
        Case vbDate
            isNum = True
            CellPlain = CStr(CDbl(CDate(v)))
        Case vbDouble, vbSingle, vbInteger, vbLong, vbCurrency, vbDecimal, vbByte
            isNum = True
            CellPlain = CStr(CDbl(v))
        Case Else
            CellPlain = CStr(v)
    End Select
End Function


Private Function IndexGet(ByVal m As Object, ByVal k As String) As Long
    If TypeName(m) = "Dictionary" Then
        If m.Exists(k) Then IndexGet = m.Item(k)
    Else
        On Error Resume Next
        IndexGet = m.Item("k" & k)
        If Err.Number <> 0 Then IndexGet = 0
        Err.Clear
        On Error GoTo 0
    End If
End Function


Private Sub IndexPut(ByVal m As Object, ByVal k As String, ByVal v As Long)
    If IndexGet(m, k) > 0 Then Exit Sub
    If TypeName(m) = "Dictionary" Then
        m.Item(k) = v
    Else
        m.Add v, "k" & k
    End If
End Sub


Private Function ColumnArray(ByVal rng As Object) As Variant
    Dim one(1 To 1, 1 To 1) As Variant
    If rng.Cells.Count = 1 Then
        one(1, 1) = rng.Value
        ColumnArray = one
    Else
        ColumnArray = rng.Value
    End If
End Function


' Eslesmeyen her farkli deger icin neden ve oneri uretir, adedi dondurur
Private Function DiagnoseKeys(ByRef keys As Variant, ByRef list As Variant, ByRef items() As MisItem) As Long
    Dim nL As Long, lRaw() As String, lNum() As Boolean, lFold() As String, r As Long, s As String, isNum As Boolean, i As Long
    Dim mExact As Object, mClean As Object, mPlain As Object, mFold As Object, mAlnum As Object, seen As Object, idx As Long, n As Long, tagK As String, k As Long
    Dim cap As Long, c As String, f As String
    Set mExact = NewSet()
    Set mClean = NewSet()
    Set mPlain = NewSet()
    Set mFold = NewSet()
    Set mAlnum = NewSet()
    Set seen = NewSet()
    ReDim lRaw(1 To UBound(list, 1))
    ReDim lNum(1 To UBound(list, 1))
    ReDim lFold(1 To UBound(list, 1))
    For r = 1 To UBound(list, 1)
        s = CellPlain(list(r, 1), isNum)
        If Len(s) > 0 Then
            tagK = IIf(isNum, "n:", "s:") & LCase$(s)
            If IndexGet(mExact, tagK) = 0 Then
                nL = nL + 1
                lRaw(nL) = s
                lNum(nL) = isNum
                f = FoldTr(s)
                lFold(nL) = f
                IndexPut mExact, tagK, nL
                If Not isNum Then IndexPut mClean, LCase$(CleanInvisible(s)), nL
                IndexPut mPlain, IIf(isNum, "n:", "s:") & CleanInvisible(s), nL
                IndexPut mFold, f, nL
                If Len(AlnumOnly(f)) > 0 Then IndexPut mAlnum, AlnumOnly(f), nL
            End If
        End If
    Next r
    cap = 16
    ReDim items(1 To cap)
    For r = 1 To UBound(keys, 1)
        s = CellPlain(keys(r, 1), isNum)
        If Len(s) > 0 Then
            tagK = IIf(isNum, "n:", "s:") & LCase$(s)
            If IndexGet(mExact, tagK) = 0 Then
                k = IndexGet(seen, IIf(isNum, "n:", "s:") & s)
                If k > 0 Then
                    items(k).Cnt = items(k).Cnt + 1
                Else
                    n = n + 1
                    If n > cap Then
                        cap = cap * 2
                        ReDim Preserve items(1 To cap)
                    End If
                    IndexPut seen, IIf(isNum, "n:", "s:") & s, n
                    items(n).KeyRaw = s
                    items(n).KeyIsNum = isNum
                    items(n).Cnt = 1
                    ClassifyOne items(n), lRaw, lNum, lFold, nL, mClean, mPlain, mFold, mAlnum
                End If
            End If
        End If
    Next r
    DiagnoseKeys = n
End Function


Private Sub CopyItem(ByRef dst As MisItem, ByRef src As MisItem)
    dst.KeyRaw = src.KeyRaw
    dst.ListRaw = src.ListRaw
    dst.KeyIsNum = src.KeyIsNum
    dst.ListIsNum = src.ListIsNum
    dst.Cnt = src.Cnt
    dst.Reason = src.Reason
    dst.Detail = src.Detail
    dst.Safe = src.Safe
    dst.FixKey = src.FixKey
End Sub


Private Sub SetMatch(ByRef it As MisItem, ByVal idx As Long, ByRef lRaw() As String, ByRef lNum() As Boolean)
    it.ListRaw = lRaw(idx)
    it.ListIsNum = lNum(idx)
End Sub


Private Sub ClassifyOne(ByRef it As MisItem, ByRef lRaw() As String, ByRef lNum() As Boolean, ByRef lFold() As String, ByVal nL As Long, ByVal mClean As Object, ByVal mPlain As Object, ByVal mFold As Object, ByVal mAlnum As Object)
    Dim s As String, idx As Long, f As String, sp As String, i As Long, limit As Long, d As Long, best As Long, bestIdx As Long, ties As Long, fa As String, otherTag As String

    s = it.KeyRaw
    f = FoldTr(s)
    ' Sayi ile metin farki
    otherTag = IIf(it.KeyIsNum, "s:", "n:") & CleanInvisible(s)
    idx = IndexGet(mPlain, otherTag)
    If idx > 0 Then
        SetMatch it, idx, lRaw, lNum
        it.Reason = TX("Say\u0131 metin olarak kay\u0131tl\u0131")
        it.FixKey = Not it.KeyIsNum
        If it.FixKey Then
            it.Detail = LX(TX("Bu tablodaki de\u011Fer metin, listedeki say\u0131."))
        Else
            it.Detail = LX(TX("Listedeki de\u011Fer metin, bu tablodaki say\u0131."))
        End If
        it.Safe = True
        Exit Sub
    End If
    If it.KeyIsNum Then
        it.Reason = "Listede yok"
        it.FixKey = True
        it.Detail = LX(TX("Yak\u0131n bir de\u011Fer bulunamad\u0131. Do\u011Frusunu biliyorsan Yeni de\u011Fer s\u00FCtununa yaz."))
        Exit Sub
    End If
    ' Bosluk veya gorunmez karakter
    idx = IndexGet(mClean, LCase$(CleanInvisible(s)))
    If idx > 0 Then
        SetMatch it, idx, lRaw, lNum
        sp = SpaceProblem(s)
        it.Reason = TX("Bo\u015Fluk veya g\u00F6r\u00FCnmez karakter")
        it.Safe = True
        If Len(sp) > 0 Then
            it.FixKey = True
            it.Detail = LX(TX("Bu tablodaki de\u011Ferin ")) & sp & "."
        Else
            it.FixKey = False
            it.Detail = LX(TX("Listedeki de\u011Ferin ")) & SpaceProblem(it.ListRaw) & "."
        End If
        Exit Sub
    End If
    ' Turkce karakter veya buyuk/kucuk harf
    idx = IndexGet(mFold, f)
    If idx > 0 Then
        SetMatch it, idx, lRaw, lNum
        it.Safe = True
        If UpperTr(CleanInvisible(s)) = UpperTr(CleanInvisible(it.ListRaw)) Then
            it.Reason = LX(TX("B\u00FCy\u00FCk/k\u00FC\u00E7\u00FCk harf fark\u0131"))
        Else
            it.Reason = LX(TX("T\u00FCrk\u00E7e karakter fark\u0131"))
        End If
        If TrScore(CleanInvisible(s)) > TrScore(CleanInvisible(it.ListRaw)) Then
            it.FixKey = False
            it.Detail = LX(TX("Listedeki yaz\u0131m eksik g\u00F6r\u00FCn\u00FCyor: ")) & it.ListRaw
        Else
            it.FixKey = True
            it.Detail = LX(TX("Bu tablodaki yaz\u0131m eksik g\u00F6r\u00FCn\u00FCyor: ")) & s
        End If
        Exit Sub
    End If
    ' Noktalama
    fa = AlnumOnly(f)
    If Len(fa) > 0 Then
        idx = IndexGet(mAlnum, fa)
        If idx > 0 Then
            SetMatch it, idx, lRaw, lNum
            it.Reason = TX("Noktalama fark\u0131")
            it.Detail = LX(TX("Harfler ayn\u0131, nokta veya i\u015Faretler farkl\u0131."))
            it.FixKey = True
            it.Safe = True
            Exit Sub
        End If
    End If
    ' Olasi yazim hatasi: kisa kodlarda ve rakami farkli degerlerde onerilmez
    If Len(fa) >= 4 Then
        If Len(fa) >= 8 Then limit = 2 Else limit = 1
        best = limit + 1
        For i = 1 To nL
            If Not lNum(i) Then
                d = EditDistance(fa, AlnumOnly(lFold(i)), limit)
                If d <= limit And DigitsIn(fa) = DigitsIn(AlnumOnly(lFold(i))) Then
                    If d < best Then
                        best = d
                        bestIdx = i
                        ties = 1
                    ElseIf d = best Then
                        ties = ties + 1
                    End If
                End If
            End If
        Next i
        If bestIdx > 0 Then
            SetMatch it, bestIdx, lRaw, lNum
            it.Reason = TX("Olas\u0131 yaz\u0131m hatas\u0131")
            it.FixKey = True
            it.Safe = False
            If ties > 1 Then
                it.Detail = LX(TX("Birden fazla benzer de\u011Fer var. \u00D6nerileni kontrol et."))
            Else
                it.Detail = best & LX(TX(" harf farkl\u0131. \u00D6nerileni kontrol et."))
            End If
            Exit Sub
        End If
    End If
    it.Reason = "Listede yok"
    it.FixKey = True
    it.Detail = LX(TX("Yak\u0131n bir de\u011Fer bulunamad\u0131. Do\u011Frusunu biliyorsan Yeni de\u011Fer s\u00FCtununa yaz."))
End Sub


Private Function UpperTr(ByVal s As String) As String
    ' Windows dil ayarindan bagimsiz Turkce buyuk harf
    Dim r As String
    r = Replace(s, "i", ChrW$(304))
    r = Replace(r, ChrW$(305), "I")
    UpperTr = UCase$(r)
End Function


' ---------- Eslesmeme akisi ----------

Private Function AskThree(ByVal prompt As String) As Long
    ' 1 = Evet, 2 = Hayir, 3 = Iptal
    Select Case MsgBox(prompt, vbYesNoCancel + vbQuestion, "Otopano")
        Case vbYes: AskThree = 1
        Case vbNo: AskThree = 2
        Case Else: AskThree = 3
    End Select
End Function


' Excel'in kendi eslestirmesi bulduysa kalemi eler (buyuk/kucuk harf davranisi dile gore degisebilir)
Private Function ExcelFinds(ByRef it As MisItem, ByVal listRng As Object) As Boolean
    Dim v As Variant, q As Variant
    On Error GoTo NoEngine
    If it.KeyIsNum Then q = CDbl(it.KeyRaw) Else q = it.KeyRaw
    If Len(it.KeyRaw) > 200 Then Exit Function
    v = Application.Match(q, listRng, 0)
    ExcelFinds = Not IsError(v)
    Exit Function
NoEngine:
    Err.Clear
End Function


Private Function FixText(ByRef it As MisItem) As String
    If Not it.Safe And it.Reason = "Listede yok" Then Exit Function
    If it.FixKey Then
        FixText = LX(TX("Bu tablodaki de\u011Fer listedeki gibi yaz\u0131l\u0131r"))
    Else
        FixText = LX(TX("Listedeki de\u011Fer bu tablodaki gibi yaz\u0131l\u0131r"))
    End If
End Function


Private Sub MismatchFlow(ByVal keyRng As Object, ByVal listRng As Object, ByVal doneLabel As String)
    Dim keys As Variant, list As Variant, items() As MisItem, n As Long, i As Long, kept() As MisItem, m As Long, rowsBad As Long
    Dim nSafe As Long, nTypo As Long, nNone As Long, nListSide As Long, msg As String, ex As String, ans As Long, wsR As Object, sumSpace As Long, sumTr As Long, sumNum As Long, sumPunct As Long, nCase As Long, caseNote As String
    keys = ColumnArray(keyRng)
    list = ColumnArray(listRng)
    n = DiagnoseKeys(keys, list, items)
    If n > 0 Then
        ReDim kept(1 To n)
        For i = 1 To n
            If Not ExcelFinds(items(i), listRng) Then
                m = m + 1
                CopyItem kept(m), items(i)
            Else
                nCase = nCase + items(i).Cnt
            End If
        Next i
    End If
    ' Excel'in kendisinin eslestirdigi (buyuk/kucuk harf farki) satirlar listeden cikar ama soylenir (tarayicidaki gibi)
    If nCase > 0 Then caseNote = nCase & TX(" sat\u0131r yaln\u0131z b\u00FCy\u00FCk/k\u00FC\u00E7\u00FCk harfle farkl\u0131; Excel bunlar\u0131 e\u015Fle\u015Ftirir, ba\u015Fka sistemlerde (SQL, Python) e\u015Fle\u015Fmez.")
    If m > 0 And mReplay Then
        For i = 1 To m
            rowsBad = rowsBad + kept(i).Cnt
        Next i
        If mRepFix Then
            Set wsR = WriteReport(kept, m, keyRng, listRng, True)
            ApplyFixes wsR, True
        Else
            mRepNotes = mRepNotes & rowsBad & LX(TX(" sat\u0131r e\u015Fle\u015Fmedi. E\u015Fle\u015Fme kontrol\u00FCn\u00FC \u00E7al\u0131\u015Ft\u0131rabilirsin.")) & vbCrLf
        End If
        Exit Sub
    End If
    If m = 0 Then
        If mReplay Then Exit Sub
        If Len(doneLabel) > 0 Then
            Finish 0, doneLabel
        Else
            Say LX(TX("T\u00FCm de\u011Ferler listede bulundu.")) & IIf(Len(caseNote) > 0, " " & caseNote, "")
        End If
        Exit Sub
    End If
    For i = 1 To m
        rowsBad = rowsBad + kept(i).Cnt
        If kept(i).Safe Then
            nSafe = nSafe + kept(i).Cnt
            If Not kept(i).FixKey Then nListSide = nListSide + 1
            Select Case kept(i).Reason
                Case TX("Bo\u015Fluk veya g\u00F6r\u00FCnmez karakter"): sumSpace = sumSpace + kept(i).Cnt
                Case TX("Say\u0131 metin olarak kay\u0131tl\u0131"): sumNum = sumNum + kept(i).Cnt
                Case TX("Noktalama fark\u0131"): sumPunct = sumPunct + kept(i).Cnt
                Case Else: sumTr = sumTr + kept(i).Cnt
            End Select
        ElseIf kept(i).Reason = TX("Olas\u0131 yaz\u0131m hatas\u0131") Then
            nTypo = nTypo + kept(i).Cnt
        Else
            nNone = nNone + kept(i).Cnt
        End If
    Next i
    msg = rowsBad & LX(TX(" sat\u0131r listede e\u015Fle\u015Fmedi:")) & vbCrLf
    If sumSpace > 0 Then msg = msg & LX(TX("- Bo\u015Fluk veya g\u00F6r\u00FCnmez karakter: ")) & sumSpace & vbCrLf
    If sumTr > 0 Then msg = msg & LX(TX("- T\u00FCrk\u00E7e karakter veya harf fark\u0131: ")) & sumTr & vbCrLf
    If sumNum > 0 Then msg = msg & LX(TX("- Metin olarak kay\u0131tl\u0131 say\u0131: ")) & sumNum & vbCrLf
    If sumPunct > 0 Then msg = msg & LX(TX("- Noktalama fark\u0131: ")) & sumPunct & vbCrLf
    If nTypo > 0 Then msg = msg & LX(TX("- Olas\u0131 yaz\u0131m hatas\u0131: ")) & nTypo & vbCrLf
    If nNone > 0 Then msg = msg & LX(TX("- Listede ger\u00E7ekten yok: ")) & nNone & vbCrLf
    For i = 1 To m
        If Len(FixText(kept(i))) > 0 Then
            ex = vbCrLf & LX(TX("\u00D6rnek: [")) & kept(i).KeyRaw & LX("] ve [") & kept(i).ListRaw & "]. " & kept(i).Detail & vbCrLf
            Exit For
        End If
    Next i
    msg = msg & ex & vbCrLf
    If Len(caseNote) > 0 Then msg = msg & caseNote & vbCrLf & vbCrLf
    If nSafe > 0 Then
        msg = msg & LX("Evet: Kesin olan ") & nSafe & LX(TX(" sat\u0131rl\u0131k fark\u0131 \u015Fimdi d\u00FCzelt.")) & vbCrLf
        If nListSide > 0 Then msg = msg & "(" & nListSide & LX(TX(" de\u011Fer listede de\u011Fi\u015Fir. Liste ba\u015Fka dosyadaysa o dosyay\u0131 sen kaydedersin.)")) & vbCrLf
        msg = msg & LX(TX("Hay\u0131r: \u00D6nce tek tek bakaca\u011F\u0131m, rapor sayfas\u0131 a\u00E7.")) & vbCrLf & LX(TX("\u0130ptal: Hi\u00E7bir \u015Feyi de\u011Fi\u015Ftirme."))
        ans = AskThree(msg)
    Else
        msg = msg & LX(TX("Evet: Rapor sayfas\u0131 a\u00E7, tek tek bakay\u0131m.")) & vbCrLf & LX(TX("Hay\u0131r: Hi\u00E7bir \u015Feyi de\u011Fi\u015Ftirme."))
        If AskYesUI(msg) Then ans = 2 Else ans = 3
    End If
    If ans = 3 Then Exit Sub
    If ans = 1 Then mStepFix = True
    Set wsR = WriteReport(kept, m, keyRng, listRng, ans = 1)
    If ans = 1 Then
        ApplyFixes wsR, True
    Else
        wsR.Activate
        Say LX(TX("Rapor sayfas\u0131nda D\u00FCzelt s\u00FCtununu Evet veya Hay\u0131r yap, gerekirse \u00F6nerilen de\u011Feri de\u011Fi\u015Ftir. Sonra men\u00FCden E\u015Fle\u015Fme d\u00FCzeltmelerini uygula'y\u0131 se\u00E7."))
    End If
End Sub


Private Sub PutCellRef(ByVal ws As Object, ByVal rowN As Long, ByVal rng As Object)
    ws.Cells(rowN, 2).NumberFormat = "@"
    ws.Cells(rowN, 3).NumberFormat = "@"
    ws.Cells(rowN, 4).NumberFormat = "@"
    ws.Cells(rowN, 2).Value = rng.Worksheet.Parent.Name
    ws.Cells(rowN, 3).Value = rng.Worksheet.Name
    ws.Cells(rowN, 4).Value = rng.Address
End Sub


Private Function ReadCellRef(ByVal ws As Object, ByVal rowN As Long) As Object
    Set ReadCellRef = Application.Workbooks(CStr(ws.Cells(rowN, 2).Value)).Worksheets(CStr(ws.Cells(rowN, 3).Value)).Range(CStr(ws.Cells(rowN, 4).Value))
End Function


Private Function WriteReport(ByRef items() As MisItem, ByVal m As Long, ByVal keyRng As Object, ByVal listRng As Object, ByVal safeOnly As Boolean) As Object
    Dim wb As Object, ws As Object, heads As Variant, i As Long, r As Long, nm As String
    Set wb = keyRng.Worksheet.Parent
    nm = "Eslesme_Raporu"
    Application.DisplayAlerts = False
    On Error Resume Next
    wb.Worksheets(nm).Delete
    On Error GoTo 0
    Application.DisplayAlerts = True
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = nm
    ws.Range("A1").Value = LX(TX("E\u015Fle\u015Fme raporu"))
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    ws.Cells(2, 1).Value = LX("Bu tablo")
    PutCellRef ws, 2, keyRng
    ws.Cells(3, 1).Value = "Liste"
    PutCellRef ws, 3, listRng
    heads = Array(LX(TX("Bu tablodaki de\u011Fer")), LX(TX("Listedeki de\u011Fer")), LX(TX("Sat\u0131r")), LX("Neden"), LX(TX("A\u00E7\u0131klama")), LX(TX("D\u00FCzelt")), LX(TX("De\u011Fi\u015Fecek taraf")), LX(TX("Yeni de\u011Fer")), LX("Durum"), LX(TX("T\u00FCr")))
    For i = 0 To 9
        ws.Cells(5, i + 1).Value = heads(i)
    Next i
    ws.Range("A5:J5").Font.Bold = True
    ws.Range("A5:J5").Font.Color = RGB(255, 255, 255)
    ws.Range("A5:J5").Interior.Color = RGB(22, 32, 44)
    r = 6
    If m > 0 Then
        ws.Range(ws.Cells(6, 1), ws.Cells(5 + m, 2)).NumberFormat = "@"
        ws.Range(ws.Cells(6, 8), ws.Cells(5 + m, 8)).NumberFormat = "@"
    End If
    For i = 1 To m
        ws.Cells(r, 1).Value = items(i).KeyRaw
        ws.Cells(r, 2).Value = items(i).ListRaw
        ws.Cells(r, 3).Value = items(i).Cnt
        ws.Cells(r, 4).Value = items(i).Reason
        ws.Cells(r, 5).Value = items(i).Detail
        If items(i).Safe Then
            ws.Cells(r, 6).Value = "Evet"
        Else
            ws.Cells(r, 6).Value = LX(TX("Hay\u0131r"))
        End If
        If items(i).FixKey Then
            ws.Cells(r, 7).Value = LX("Bu tablo")
            ws.Cells(r, 8).Value = items(i).ListRaw
        Else
            ws.Cells(r, 7).Value = "Liste"
            ws.Cells(r, 8).Value = items(i).KeyRaw
        End If
        If items(i).Reason = "Listede yok" Then ws.Cells(r, 8).Value = ""
        ' Tur: degistirilecek hucrenin eski turu ve yeni degerin turu
        ws.Cells(r, 10).Value = IIf(items(i).KeyIsNum, "n", "s") & IIf(items(i).ListIsNum, "n", "s")
        r = r + 1
    Next i
    On Error Resume Next
    If m > 0 Then
        ws.Range(ws.Cells(6, 6), ws.Cells(5 + m, 7)).Interior.Color = RGB(255, 242, 204)
        ws.Range(ws.Cells(6, 8), ws.Cells(5 + m, 8)).Interior.Color = RGB(255, 242, 204)
        ReportValidation ws, m
    End If
    ws.Columns(10).Hidden = True
    ws.Columns(1).ColumnWidth = 26
    ws.Columns(2).ColumnWidth = 26
    ws.Columns(3).ColumnWidth = 7
    ws.Columns(4).ColumnWidth = 30
    ws.Columns(5).ColumnWidth = 48
    ws.Columns(6).ColumnWidth = 8
    ws.Columns(7).ColumnWidth = 15
    ws.Columns(8).ColumnWidth = 26
    ws.Columns(9).ColumnWidth = 24
    On Error GoTo 0
    Set WriteReport = ws
End Function


Private Sub ReportValidation(ByVal ws As Object, ByVal m As Long)
    ws.Range("L1").Value = "Evet"
    ws.Range("L2").Value = LX(TX("Hay\u0131r"))
    ws.Range("M1").Value = LX("Bu tablo")
    ws.Range("M2").Value = "Liste"
    ws.Columns(12).Hidden = True
    ws.Columns(13).Hidden = True
    ws.Range(ws.Cells(6, 6), ws.Cells(5 + m, 6)).Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$L$1:$L$2"
    ws.Range(ws.Cells(6, 7), ws.Cells(5 + m, 7)).Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$M$1:$M$2"
End Sub

Public Sub F_EslesmeUygula()
    BeginStep "F_EslesmeUygula"
    Do_F_EslesmeUygula
    EndStep
End Sub


Private Sub Do_F_EslesmeUygula()
    Dim ws As Object
    On Error GoTo Fail
    Set ws = Nothing
    On Error Resume Next
    Set ws = Application.ActiveWorkbook.Worksheets("Eslesme_Raporu")
    On Error GoTo Fail
    If ws Is Nothing Then
        Say LX(TX("Bu dosyada e\u015Fle\u015Fme raporu yok. \u00D6nce E\u015Fle\u015Fme kontrol\u00FCn\u00FC \u00E7al\u0131\u015Ft\u0131r."))
        Exit Sub
    End If
    ApplyFixes ws, False
    Exit Sub
Fail:
    Oops
End Sub


Private Sub ReplaceIn(ByVal rng As Object, ByVal oldText As String, ByVal oldIsNum As Boolean, ByVal newText As String, ByVal newIsNum As Boolean, ByRef changed As Long)
    Dim arr As Variant, r As Long, s As String, isNum As Boolean, cellX As Object, nowFormula As Variant
    arr = ColumnArray(rng)
    For r = 1 To UBound(arr, 1)
        s = CellPlain(arr(r, 1), isNum)
        If isNum = oldIsNum And s = oldText And Len(s) > 0 Then
            Set cellX = rng.Cells(r, 1)
            If Not cellX.HasFormula Then
                RememberFix cellX
                If newIsNum Then
                    cellX.NumberFormat = "General"
                    cellX.Value = CDbl(newText)
                Else
                    If oldIsNum Then cellX.NumberFormat = "@"
                    cellX.Value = "'" & newText
                End If
                changed = changed + 1
            End If
        End If
    Next r
End Sub


Private Sub RememberFix(ByVal cellX As Object)
    mStepWrote = True
    mFixN = mFixN + 1
    If mFixN = 1 Then
        ReDim mFixCells(1 To 256)
        ReDim mFixOld(1 To 256)
    ElseIf mFixN > UBound(mFixCells) Then
        ReDim Preserve mFixCells(1 To mFixN * 2)
        ReDim Preserve mFixOld(1 To mFixN * 2)
    End If
    Set mFixCells(mFixN) = cellX
    mFixOld(mFixN) = cellX.Formula
End Sub


Private Sub ApplyFixes(ByVal ws As Object, ByVal safeOnly As Boolean)
    Dim keyRng As Object, listRng As Object, r As Long, lastR As Long, changed As Long, total As Long, side As String, tp As String, oldT As String, newT As String, keyNum As Boolean, listNum As Boolean, again As Long
    Dim keys As Variant, list As Variant, items() As MisItem, i As Long, rowsLeft As Long, skipped As Long
    Set keyRng = ReadCellRef(ws, 2)
    Set listRng = ReadCellRef(ws, 3)
    mFixN = 0
    Set mUndoSheet = Nothing
    lastR = 5
    Do While Len(CStr(ws.Cells(lastR + 1, 1).Formula)) > 0
        lastR = lastR + 1
    Loop
    For r = 6 To lastR
        If CStr(ws.Cells(r, 6).Value) = "Evet" And Len(CStr(ws.Cells(r, 9).Value)) = 0 Then
            newT = CStr(ws.Cells(r, 8).Value)
            If Len(newT) > 0 Then
                side = CStr(ws.Cells(r, 7).Value)
                tp = CStr(ws.Cells(r, 10).Value)
                keyNum = (Left$(tp, 1) = "n")
                listNum = (Right$(tp, 1) = "n")
                changed = 0
                If side = "Liste" Then
                    oldT = CStr(ws.Cells(r, 2).Value)
                    ReplaceIn listRng, oldT, listNum, newT, keyNum, changed
                Else
                    oldT = CStr(ws.Cells(r, 1).Value)
                    ReplaceIn keyRng, oldT, keyNum, newT, listNum, changed
                End If
                ws.Cells(r, 9).Value = changed & LX(TX(" h\u00FCcre d\u00FCzeltildi"))
                total = total + changed
            End If
        End If
    Next r
    If mFixN > 0 Then
        On Error Resume Next
        Application.OnUndo LX(TX("E\u015Fle\u015Fme d\u00FCzeltmelerini geri al")), "'" & ThisWorkbook.Name & "'!Otoformul_GeriAl"
        On Error GoTo 0
    End If
    Application.Calculate
    keys = ColumnArray(keyRng)
    list = ColumnArray(listRng)
    again = DiagnoseKeys(keys, list, items)
    For i = 1 To again
        If Not ExcelFinds(items(i), listRng) Then rowsLeft = rowsLeft + items(i).Cnt
    Next i
    If rowsLeft > 0 Then
        Say total & LX(TX(" h\u00FCcre d\u00FCzeltildi. ")) & rowsLeft & LX(TX(" sat\u0131r h\u00E2l\u00E2 e\u015Fle\u015Fmiyor. Eslesme_Raporu sayfas\u0131na bak. Ctrl+Z ile geri alabilirsin."))
    Else
        Say total & LX(TX(" h\u00FCcre d\u00FCzeltildi. T\u00FCm sat\u0131rlar e\u015Fle\u015Fti. Ctrl+Z ile geri alabilirsin."))
    End If
End Sub


Private Function NewSet() As Object
    Dim d As Object
    On Error Resume Next
    Set d = CreateObject("Scripting.Dictionary")
    On Error GoTo 0
    If d Is Nothing Then
        Set NewSet = New Collection
    Else
        Set NewSet = d
    End If
End Function


' ---------- ETOPLA, EGERSAY, EGERORTALAMA ----------

Private Sub Conditional(ByVal fn As String, ByVal needsTarget As Boolean, ByVal headerBase As String)
    Dim errs As Long, cc As Object, t As TableCtx, perRow As Boolean, cSum As Object, critCells(1 To 3) As Object, crit(1 To 3) As String, n As Long, more As Boolean
    Dim i As Long, whole As Boolean, r1 As Long, r2 As Long, f As String, raw As String, valCol As Long, h As String, target As Object, dest As Object, home As Object, first As Object
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    perRow = AskYes(LX(TX("Evet: Tablodaki her sat\u0131r i\u00E7in ayr\u0131 hesapla (yeni s\u00FCtun a\u00E7\u0131l\u0131r).")) & vbCrLf & LX(TX("Hay\u0131r: Yazaca\u011F\u0131m ko\u015Fula g\u00F6re tek sonu\u00E7 hesapla (bir h\u00FCcreye yaz\u0131l\u0131r).")))
    Set home = t.outWs
    If needsTarget Then
        Set cSum = PickCell(LX(TX("Hesaplanacak say\u0131 s\u00FCtunundan bir h\u00FCcre se\u00E7. Ba\u015Fka sayfa da olabilir.")))
        If cSum Is Nothing Then Exit Sub
    End If
    more = True
    Do While more And n < 3
        Set cc = PickCell(LX(TX("Ko\u015Fulun bak\u0131laca\u011F\u0131 s\u00FCtundan bir h\u00FCcre se\u00E7.")))
        If cc Is Nothing Then Exit Sub
        n = n + 1
        Set critCells(n) = cc
        If perRow Then
            If Not PickSameSheet(t, LX(TX("Bu tablodaki hangi s\u00FCtunun de\u011Feri arans\u0131n? Bir h\u00FCcre se\u00E7.")), valCol) Then Exit Sub
            crit(n) = RowRef(t, valCol)
        Else
            If Not AskText(LX(TX("\u00D6l\u00E7\u00FCt ne olsun?")) & vbCrLf & LX(TX("\u00D6rnek: Ege, >100, <>0, Ege* (Ege ile ba\u015Flayan)")), "", raw) Then Exit Sub
            crit(n) = CriteriaLit(raw)
        End If
        If n < 3 Then more = AskYes(LX(TX("Ba\u015Fka ko\u015Ful eklensin mi?")))
    Loop
    If n = 0 Then Exit Sub
    If needsTarget Then Set first = cSum Else Set first = critCells(1)
    whole = ColumnIsClean(first)
    For i = 1 To n
        whole = whole And ColumnIsClean(critCells(i))
    Next i
    DataRows first, r1, r2
    If needsTarget Then f = SpanRef(cSum.Worksheet, cSum.Column, cSum.Column, whole, r1, r2, home) & ","
    For i = 1 To n
        f = f & SpanRef(critCells(i).Worksheet, critCells(i).Column, critCells(i).Column, whole, r1, r2, home) & "," & crit(i)
        If i < n Then f = f & ","
    Next i
    f = "=" & fn & "(" & f & ")"
    If perRow Then
        If needsTarget Then h = headerBase & " " & CStr(cSum.Worksheet.Cells(cSum.CurrentRegion.Row, cSum.Column).Text) Else h = headerBase
        errs = NewColumn(t, h, f, "", target)
        If n = 1 And critCells(1).Worksheet.Name <> t.ws.Name Then
            Dim rr1 As Long, rr2 As Long
            DataRows critCells(1), rr1, rr2
            MismatchFlow t.ws.Range(t.ws.Cells(t.firstRow, valCol), t.ws.Cells(t.lastRow, valCol)), critCells(1).Worksheet.Range(critCells(1).Worksheet.Cells(rr1, critCells(1).Column), critCells(1).Worksheet.Cells(rr2, critCells(1).Column)), h
        Else
            Finish errs, h
        End If
    Else
        Set dest = PickExact(LX(TX("Sonu\u00E7 hangi h\u00FCcreye yaz\u0131ls\u0131n?")))
        If dest Is Nothing Then Exit Sub
        If Len(CStr(dest.Formula)) > 0 Then
            If Not mReplay Then
                If Not AskYesUI(LX(TX("Bu h\u00FCcre dolu. \u00DCzerine yaz\u0131ls\u0131n m\u0131?"))) Then Exit Sub
            End If
        End If
        SaveUndo dest
        If dest.Worksheet.Name <> home.Name Then f = RebuildForSheet(f, critCells, n, cSum, needsTarget, whole, r1, r2, dest.Worksheet, crit, fn)
        dest.Formula = f
        Application.Calculate
        Finish CountErrors(dest), headerBase
    End If
    Exit Sub
Fail:
    Oops
End Sub


' Sonuc baska sayfaya yaziliyorsa basvurular o sayfaya gore yeniden kurulur
Private Function RebuildForSheet(ByVal f As String, ByRef critCells() As Object, ByVal n As Long, ByVal cSum As Object, ByVal needsTarget As Boolean, ByVal whole As Boolean, ByVal r1 As Long, ByVal r2 As Long, ByVal home As Object, ByRef crit() As String, ByVal fn As String) As String
    Dim s As String, i As Long
    If needsTarget Then s = SpanRef(cSum.Worksheet, cSum.Column, cSum.Column, whole, r1, r2, home) & ","
    For i = 1 To n
        s = s & SpanRef(critCells(i).Worksheet, critCells(i).Column, critCells(i).Column, whole, r1, r2, home) & "," & crit(i)
        If i < n Then s = s & ","
    Next i
    RebuildForSheet = "=" & fn & "(" & s & ")"
End Function

Public Sub F_Etopla()
    BeginStep "F_Etopla"
    Do_F_Etopla
    EndStep
End Sub


Private Sub Do_F_Etopla()
    Conditional "SUMIFS", True, LX("Toplam")
End Sub

Public Sub F_Egersay()
    BeginStep "F_Egersay"
    Do_F_Egersay
    EndStep
End Sub

Private Sub Do_F_Egersay()
    Conditional "COUNTIFS", False, LX(TX("Kay\u0131t say\u0131s\u0131"))
End Sub

Public Sub F_EgerOrtalama()
    BeginStep "F_EgerOrtalama"
    Do_F_EgerOrtalama
    EndStep
End Sub

Private Sub Do_F_EgerOrtalama()
    Conditional "AVERAGEIFS", True, LX("Ortalama")
End Sub


' ---------- Toplam satiri ----------

Private Sub SummaryRow(ByVal fn As String, ByVal label As String)
    Dim t As TableCtx, sel As Object, c As Long, c1 As Long, c2 As Long, rowN As Long, written As Long, L As String, rng As Object, cellS As Object, skip As Long
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    Set sel = Application.Selection
    c1 = sel.Column
    c2 = sel.Column + sel.Columns.Count - 1
    If c1 < t.firstCol Then c1 = t.firstCol
    If c2 > t.lastCol Then c2 = t.lastCol
    rowN = t.lastRow + 1
    If Application.WorksheetFunction.CountA(t.ws.Range(t.ws.Cells(rowN, c1), t.ws.Cells(rowN, c2))) > 0 Then
        Say LX(TX("Tablonun hemen alt\u0131ndaki sat\u0131r dolu. \u00D6nce bir sat\u0131r a\u00E7."))
        Exit Sub
    End If
    SaveUndo t.ws.Range(t.ws.Cells(rowN, t.firstCol), t.ws.Cells(rowN, t.lastCol))
    For c = c1 To c2
        Set rng = t.ws.Range(t.ws.Cells(t.firstRow, c), t.ws.Cells(t.lastRow, c))
        If fn = "COUNTA" Or Application.WorksheetFunction.Count(rng) > 0 Then
            L = ColLetters(c)
            Set cellS = t.ws.Cells(rowN, c)
            cellS.Formula = "=" & fn & "(" & L & t.firstRow & ":" & L & t.lastRow & ")"
            If fn = "SUM" Or fn = "AVERAGE" Or fn = "MAX" Or fn = "MIN" Then cellS.NumberFormat = t.ws.Cells(t.lastRow, c).NumberFormat
            cellS.Font.Bold = True
            written = written + 1
        Else
            skip = skip + 1
        End If
    Next c
    If written = 0 Then
        Say LX(TX("Se\u00E7ili s\u00FCtunlarda say\u0131 yok. Say\u0131lar metin olarak kay\u0131tl\u0131 olabilir, \u00F6nce Say\u0131ya \u00E7evir'i dene."))
        Exit Sub
    End If
    If Len(CStr(t.ws.Cells(rowN, t.firstCol).Formula)) = 0 Then
        t.ws.Cells(rowN, t.firstCol).Value = label
        t.ws.Cells(rowN, t.firstCol).Font.Bold = True
    End If
    Finish 0, label
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_Toplam()
    BeginStep "F_Toplam"
    Do_F_Toplam
    EndStep
End Sub


Private Sub Do_F_Toplam()
    SummaryRow "SUM", LX("Toplam")
End Sub

Public Sub F_Ortalama()
    BeginStep "F_Ortalama"
    Do_F_Ortalama
    EndStep
End Sub

Private Sub Do_F_Ortalama()
    SummaryRow "AVERAGE", LX("Ortalama")
End Sub

Public Sub F_Say()
    BeginStep "F_Say"
    Do_F_Say
    EndStep
End Sub

Private Sub Do_F_Say()
    SummaryRow "COUNT", LX(TX("Say\u0131 adedi"))
End Sub

Public Sub F_DoluSay()
    BeginStep "F_DoluSay"
    Do_F_DoluSay
    EndStep
End Sub

Private Sub Do_F_DoluSay()
    SummaryRow "COUNTA", LX(TX("Dolu h\u00FCcre"))
End Sub

Public Sub F_Mak()
    BeginStep "F_Mak"
    Do_F_Mak
    EndStep
End Sub

Private Sub Do_F_Mak()
    SummaryRow "MAX", LX(TX("En b\u00FCy\u00FCk"))
End Sub

Public Sub F_Min()
    BeginStep "F_Min"
    Do_F_Min
    EndStep
End Sub

Private Sub Do_F_Min()
    SummaryRow "MIN", LX(TX("En k\u00FC\u00E7\u00FCk"))
End Sub

Public Sub F_DegereCevir()
    BeginStep "F_DegereCevir"
    Do_F_DegereCevir
    EndStep
End Sub


' ---------- Arac ----------

Private Sub Do_F_DegereCevir()
    Dim rng As Object
    On Error GoTo Fail
    If TypeName(Application.Selection) <> "Range" Then Exit Sub
    Set rng = Application.Selection
    SaveUndo rng
    rng.Value = rng.Value
    Exit Sub
Fail:
    Oops
End Sub


' ---------- Kayit ----------

Public Function EncodeU(ByVal s As String) As String
    Dim i As Long, c As Long, r As String
    For i = 1 To Len(s)
        c = AscW(Mid$(s, i, 1))
        If c < 0 Then c = c + 65536
        If c >= 32 And c <= 126 And c <> 92 Then
            r = r & Mid$(s, i, 1)
        Else
            r = r & "\u" & Right$("000" & Hex$(c), 4)
        End If
    Next i
    EncodeU = r
End Function


Private Sub LogLine(ByVal s As String)
    If mInMismatch Then Exit Sub
    mBuf = mBuf & s & vbLf
End Sub


Private Function SheetToken(ByVal c As Object) As String
    If c.Worksheet.Name = mStepSheet Then
        SheetToken = "."
    ElseIf c.Worksheet.Name = OutSheetName(mStepSheet) Then
        SheetToken = "@"
    Else
        SheetToken = EncodeU(c.Worksheet.Name)
    End If
End Function


Private Function HeaderOfCell(ByVal c As Object) As String
    Dim region As Object
    On Error Resume Next
    Set region = c.CurrentRegion
    HeaderOfCell = CStr(c.Worksheet.Cells(region.Row, c.Column).Text)
    On Error GoTo 0
End Function


Private Sub BeginStep(ByVal cmd As String)
    mStepWrote = False
    mStepFix = False
    If mReplay Then Exit Sub
    mStepCmd = cmd
    mBuf = ""
    mStepActive = ""
    mStepExtra = ""
    On Error Resume Next
    mStepSheet = Application.ActiveSheet.Name
    mStepActive = HeaderOfCell(Application.ActiveCell)
    If cmd = "F_Toplam" Or cmd = "F_Ortalama" Or cmd = "F_Say" Or cmd = "F_DoluSay" Or cmd = "F_Mak" Or cmd = "F_Min" Then
        Dim c As Long, sel As Object
        Set sel = Application.Selection
        For c = 1 To sel.Columns.Count
            mStepExtra = mStepExtra & EncodeU(HeaderOfCell(sel.Cells(1, c))) & vbTab
        Next c
    End If
    On Error GoTo 0
End Sub


Private Sub AppendLog(ByVal txtLine As String)
    mLogN = mLogN + 1
    If mLogN = 1 Then
        ReDim mLog(1 To 64)
    ElseIf mLogN > UBound(mLog) Then
        ReDim Preserve mLog(1 To mLogN * 2)
    End If
    mLog(mLogN) = txtLine
End Sub


Private Sub EndStep()
    Dim parts As Variant, i As Long, lines As Variant, oneLine As String
    If mReplay Or Not mStepWrote Then Exit Sub
    If mStepCmd = "F_EslesmeUygula" Or mStepCmd = "F_EgerHata" Or mStepCmd = "F_DegereCevir" Then Exit Sub
    If Len(mStepExtra) > 0 Then
        parts = Split(mStepExtra, vbTab)
        For i = LBound(parts) To UBound(parts)
            If Len(parts(i)) > 0 Then AppendLog "S" & vbTab & mStepCmd & vbTab & parts(i) & vbTab & OutModeName() & vbTab & "0"
        Next i
        Exit Sub
    End If
    AppendLog "S" & vbTab & mStepCmd & vbTab & EncodeU(mStepActive) & vbTab & OutModeName() & vbTab & IIf(mStepFix, "1", "0")
    If Len(mBuf) > 0 Then
        lines = Split(mBuf, vbLf)
        For i = LBound(lines) To UBound(lines)
            oneLine = lines(i)
            If Len(oneLine) > 0 Then AppendLog oneLine
        Next i
    End If
End Sub


Private Function OutModeName() As String
    If mOutMode = "sheet" Then OutModeName = "sheet" Else OutModeName = "right"
End Function


' ---------- Senaryo calistirma ----------

Private Function NextItem(ByVal kind As String) As Variant
    Dim p As Variant
    mQI = mQI + 1
    If mQI > mQN Then
        mRepAbort = True
        NextItem = Array("")
        Exit Function
    End If
    p = Split(mQ(mQI), vbTab)
    If p(0) <> kind Then
        mRepAbort = True
        NextItem = Array("")
        Exit Function
    End If
    NextItem = p
End Function


Private Function FindSheet(ByVal token As String) As Object
    Dim nm As String, wb As Object, w As Object
    If token = "." Then
        Set FindSheet = mRepWs
        Exit Function
    End If
    If token = "@" Then
        Set FindSheet = FindInBook(mRepWs, OutSheetName(mRepWs.Name))
        Exit Function
    End If
    nm = TX(token)
    Set FindSheet = FindInBook(mRepWs, nm)
    If Not FindSheet Is Nothing Then Exit Function
    On Error Resume Next
    For Each wb In Application.Workbooks
        For Each w In wb.Worksheets
            If FoldTr(w.Name) = FoldTr(nm) Then
                Set FindSheet = w
                On Error GoTo 0
                Exit Function
            End If
        Next w
    Next wb
    On Error GoTo 0
End Function


' Sutun adini sayfanin ilk satirlarinda arar; buyuk/kucuk harf ve Turkce karakter farkini yok sayar
Private Function FindHeaderCell(ByVal ws As Object, ByVal header As String) As Object
    Dim used As Object, r As Long, c As Long, lastC As Long, firstC As Long, r0 As Long, want As String, t2 As String
    If Len(header) = 0 Then Exit Function
    want = FoldTr(header)
    Set used = ws.UsedRange
    r0 = used.Row
    firstC = used.Column
    lastC = used.Column + used.Columns.Count - 1
    For r = r0 To r0 + 30
        For c = firstC To lastC
            t2 = CStr(ws.Cells(r, c).Text)
            If Len(t2) > 0 Then
                If FoldTr(t2) = want Then
                    Set FindHeaderCell = ws.Cells(r, c)
                    Exit Function
                End If
            End If
        Next c
    Next r
End Function


Private Function ReplayPick(ByVal prompt As String) As Object
    Dim it As Variant, ws As Object, header As String, c As Object
    it = NextItem("P")
    If mRepAbort Then Exit Function
    header = TX(CStr(it(2)))
    Set ws = FindSheet(CStr(it(1)))
    If Not ws Is Nothing Then Set c = FindHeaderCell(ws, header)
    If c Is Nothing Then
        Set c = AskCellUI("Senaryo [" & header & LX(TX("] s\u00FCtununu ar\u0131yor ama bulamad\u0131. Kar\u015F\u0131l\u0131\u011F\u0131 olan s\u00FCtundan bir h\u00FCcre se\u00E7. Vazge\u00E7ersen bu ad\u0131m atlan\u0131r.")))
        If c Is Nothing Then
            mRepAbort = True
            mRepNotes = mRepNotes & header & LX(TX(" s\u00FCtunu bulunamad\u0131, ad\u0131m atland\u0131.")) & vbCrLf
            Exit Function
        End If
    End If
    Set ReplayPick = c
End Function


Private Function ScenarioFolder() As String
    Dim f As String
    f = Application.UserLibraryPath & "Otopano_Senaryolar" & Application.PathSeparator
    On Error Resume Next
    If Len(Dir$(f, vbDirectory)) = 0 Then MkDir f
    On Error GoTo 0
    ScenarioFolder = f
End Function


Private Function SafeFile(ByVal s As String) As String
    Dim i As Long, ch As String, r As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr("\/:*?""<>|", ch) = 0 Then r = r & ch
    Next i
    If Len(Trim$(r)) = 0 Then r = LX("Senaryo")
    SafeFile = Trim$(r)
End Function


Public Sub S_KaydiSifirla()
    mLogN = 0
    Say LX(TX("Kay\u0131t temizlendi. Bundan sonraki form\u00FCller yeni senaryoya yaz\u0131l\u0131r."))
End Sub


Private Function StepCount() As Long
    Dim i As Long
    For i = 1 To mLogN
        If Left$(mLog(i), 2) = "S" & vbTab Then StepCount = StepCount + 1
    Next i
End Function


Public Sub S_SenaryoKaydet()
    Dim nm As String, f As Integer, i As Long, path As String
    On Error GoTo Fail
    If StepCount() = 0 Then
        Say LX(TX("Kaydedilecek i\u015Flem yok. Excel'i a\u00E7t\u0131ktan sonra ekledi\u011Fin form\u00FCller otomatik kaydedilir."))
        Exit Sub
    End If
    If Not AskTextUI(StepCount() & LX(TX(" ad\u0131m kaydedilecek. Senaryonun ad\u0131?")), LX(TX("Ayl\u0131k rapor")), nm) Then Exit Sub
    path = ScenarioFolder() & SafeFile(nm) & ".otopano"
    f = FreeFile
    Open path For Output As #f
    Print #f, "OTOPANO-SENARYO 1"
    For i = 1 To mLogN
        Print #f, mLog(i)
    Next i
    Close #f
    mLogN = 0
    Say LX("Kaydedildi: ") & path & vbCrLf & LX(TX("Bu dosyay\u0131 ba\u015Fkas\u0131na g\u00F6nderebilirsin. Yeni kay\u0131t ba\u015Flad\u0131."))
    Exit Sub
Fail:
    Oops
End Sub


Private Function ChooseScenario() As String
    Dim folder As String, nm As String, list(1 To 60) As String, n As Long, s As String, ans As String, v As Variant
    folder = ScenarioFolder()
    On Error Resume Next
    nm = Dir$(folder & "*.otopano")
    Do While Len(nm) > 0 And n < 60
        n = n + 1
        list(n) = nm
        s = s & n & " = " & Left$(nm, Len(nm) - 8) & vbCrLf
        nm = Dir$()
    Loop
    On Error GoTo 0
    If Not AskTextUI(LX(TX("Hangi senaryo \u00E7al\u0131\u015Fs\u0131n? Tablonda bir h\u00FCcre se\u00E7ili olmal\u0131.")) & vbCrLf & vbCrLf & s & LX(TX("0 = Ba\u015Fka bir dosya se\u00E7")), IIf(n > 0, "1", "0"), ans) Then Exit Function
    If ans = "0" Then
        v = Application.GetOpenFilename(FileFilter:="Otopano senaryosu,*.otopano", Title:=LX(TX("Senaryo se\u00E7")))
        If VarType(v) <> vbBoolean Then ChooseScenario = CStr(v)
        Exit Function
    End If
    If Not IsDigitsOnly(ans) Then Exit Function
    If CLng(ans) < 1 Or CLng(ans) > n Then Exit Function
    ChooseScenario = folder & list(CLng(ans))
End Function


Public Sub S_SenaryoCalistir()
    Dim path As String
    path = ChooseScenario()
    If Len(path) = 0 Then Exit Sub
    RunScenarioFile path
End Sub


Private Function AllowedCommand(ByVal cmd As String) As Boolean
    ' Senaryo dosyasi yalnizca menudeki formul komutlarini cagirabilir
    Dim items As Variant, i As Long
    If Left$(cmd, 2) <> "F_" Then Exit Function
    items = CommandList()
    For i = 0 To UBound(items)
        If Left$(items(i), Len(cmd) + 1) = cmd & "|" Then
            AllowedCommand = True
            Exit Function
        End If
    Next i
End Function


Private Sub RunCommand(ByVal cmd As String)
    Application.Run "'" & ThisWorkbook.Name & "'!" & cmd
End Sub


Public Sub RunScenarioFile(ByVal path As String)
    Dim content As String, f As Integer, txtLine As String, fileLines As Variant, n As Long, i As Long, j As Long, p As Variant, doneN As Long, skipN As Long, region As Object, cell0 As Object, keepMode As String, totalN As Long, w As Object
    On Error GoTo Fail
    If TypeName(Application.ActiveSheet) <> "Worksheet" Then
        Say LX(TX("\u00D6nce tablonun bulundu\u011Fu sayfay\u0131 a\u00E7."))
        Exit Sub
    End If
    Set w = Application.ActiveSheet
    If Application.WorksheetFunction.CountA(Application.ActiveCell.CurrentRegion) = 0 Then
        Say LX(TX("\u00D6nce tablonun i\u00E7inde bir h\u00FCcre se\u00E7."))
        Exit Sub
    End If
    f = FreeFile
    Open path For Input As #f
    Do While Not EOF(f)
        Line Input #f, txtLine
        n = n + 1
        content = content & txtLine & vbLf
    Loop
    Close #f
    fileLines = Split(vbLf & content, vbLf)
    If n = 0 Then
        Say LX(TX("Senaryo dosyas\u0131 bo\u015F."))
        Exit Sub
    End If
    If Left$(fileLines(1), 15) <> "OTOPANO-SENARYO" Then
        Say LX(TX("Bu bir Otopano senaryosu de\u011Fil."))
        Exit Sub
    End If
    keepMode = mOutMode
    mReplay = True
    mRepNotes = ""
    Set mRepWs = w
    i = 2
    Do While i <= n
        p = Split(fileLines(i), vbTab)
        If p(0) = "S" Then
            totalN = totalN + 1
            ReDim mQ(1 To n)
            mQN = 0
            mQI = 0
            j = i + 1
            Do While j <= n
                If Left$(fileLines(j), 2) = "S" & vbTab Then Exit Do
                mQN = mQN + 1
                mQ(mQN) = fileLines(j)
                j = j + 1
            Loop
            If RunOneStep(p) Then doneN = doneN + 1 Else skipN = skipN + 1
            i = j
        Else
            i = i + 1
        End If
    Loop
    mReplay = False
    mOutMode = keepMode
    w.Activate
    MsgBox doneN & " / " & totalN & LX(TX(" ad\u0131m \u00E7al\u0131\u015Ft\u0131.")) & IIf(skipN > 0, " " & skipN & LX(TX(" ad\u0131m atland\u0131.")), "") & IIf(Len(mRepNotes) > 0, vbCrLf & vbCrLf & mRepNotes, ""), vbInformation, "Otopano"
    Exit Sub
Fail:
    mReplay = False
    Oops
End Sub


Private Function RunOneStep(ByVal p As Variant) As Boolean
    Dim cmd As String, header As String, c As Object
    cmd = CStr(p(1))
    If Not AllowedCommand(cmd) Then
        mRepNotes = mRepNotes & cmd & LX(TX(" bu s\u00FCr\u00FCmde yok veya izinli de\u011Fil.")) & vbCrLf
        Exit Function
    End If
    header = TX(CStr(p(2)))
    mOutMode = CStr(p(3))
    mRepFix = (CStr(p(4)) = "1")
    mRepAbort = False
    mRepWs.Activate
    Set c = FindHeaderCell(mRepWs, header)
    If c Is Nothing Then
        Set c = AskCellUI("Senaryo [" & header & LX(TX("] s\u00FCtununu ar\u0131yor ama bulamad\u0131. Kar\u015F\u0131l\u0131\u011F\u0131 olan s\u00FCtundan bir h\u00FCcre se\u00E7. Vazge\u00E7ersen bu ad\u0131m atlan\u0131r.")))
        If c Is Nothing Then
            mRepNotes = mRepNotes & header & LX(TX(" s\u00FCtunu bulunamad\u0131, ad\u0131m atland\u0131.")) & vbCrLf
            Exit Function
        End If
    End If
    ' Basligin altindaki ilk veri hucresi
    c.Worksheet.Cells(c.Row + 1, c.Column).Select
    mStepWrote = False
    RunCommand cmd
    RunOneStep = mStepWrote And Not mRepAbort
End Function


' ---------- Sirayla formul ve cikti yeri ----------

Public Sub S_CiktiYeri()
    Dim ans As String
    If Not AskTextUI(LX(TX("Yeni form\u00FCller nereye yaz\u0131ls\u0131n?")) & vbCrLf & LX(TX("1 = Tablonun sa\u011F\u0131na, yeni s\u00FCtun")) & vbCrLf & LX(TX("2 = Ayr\u0131 sayfaya (sayfa ad\u0131: ... hesap)")) & vbCrLf & vbCrLf & LX(TX("\u015Eu an: ")) & IIf(mOutMode = "sheet", TX("Ayr\u0131 sayfa"), TX("Tablonun sa\u011F\u0131")), IIf(mOutMode = "sheet", "2", "1"), ans) Then Exit Sub
    If ans = "2" Then mOutMode = "sheet" Else mOutMode = "right"
End Sub


Public Sub S_SiraylaEkle()
    Dim again As Boolean
    again = True
    Do While again
        If Not PickFromList() Then Exit Do
        again = AskYesUI(LX(TX("S\u0131radaki form\u00FCle ge\u00E7ilsin mi?")))
    Loop
End Sub


' ---------- Liste ve menu ----------

Private Function CommandList() As Variant
    Dim a As Variant, b As Variant, out() As String, i As Long, n As Long
    a = BaseCommands()
    b = MergeLists(ExtraCommands(), KatalogCommands())
    n = UBound(a) + UBound(b) + 1
    ReDim out(0 To n)
    For i = 0 To UBound(a)
        out(i) = LxItem(a(i))
    Next i
    For i = 0 To UBound(b)
        out(UBound(a) + 1 + i) = LxItem(b(i))
    Next i
    CommandList = out
End Function


Private Function BaseCommands() As Variant
    BaseCommands = Array( _
        TX("F_Duseyara|D\u00DC\u015EEYARA: ba\u015Fka listeden de\u011Fer getir"), TX("F_Etopla|\u00C7OKETOPLA: ko\u015Fullu toplam"), TX("F_Egersay|\u00C7OKE\u011EERSAY: ko\u015Fullu say\u0131m"), TX("F_EgerOrtalama|\u00C7OKE\u011EERORTALAMA: ko\u015Fullu ortalama"), TX("F_EslesmeKontrol|E\u015Fle\u015Fme kontrol\u00FC: neden e\u015Fle\u015Fmiyor?"), TX("F_EslesmeUygula|E\u015Fle\u015Fme d\u00FCzeltmelerini uygula"), _
        TX("F_Eger|E\u011EER: ko\u015Fula g\u00F6re yaz (VE, YADA dahil)"), TX("F_EgerHata|E\u011EERHATA: se\u00E7ili form\u00FClleri sar"), _
        "F_Toplam|TOPLA", "F_Ortalama|ORTALAMA", TX("F_Say|BA\u011E_DE\u011E_SAY: say\u0131 adedi"), TX("F_DoluSay|BA\u011E_DE\u011E_DOLU_SAY: dolu h\u00FCcre"), TX("F_Mak|MAK: en b\u00FCy\u00FCk"), TX("F_Min|M\u0130N: en k\u00FC\u00E7\u00FCk"), _
        TX("F_Kirp|KIRP: fazla bo\u015Fluklar\u0131 sil"), TX("F_Birlestir|S\u00FCtunlar\u0131 birle\u015Ftir"), TX("F_Buyuk|B\u00DCY\u00DCKHARF"), TX("F_Kucuk|K\u00DC\u00C7\u00DCKHARF"), TX("F_Yazim|YAZIM.D\u00DCZEN\u0130"), "F_Soldan|SOLDAN", TX("F_Sagdan|SA\u011EDAN"), TX("F_Parcaal|PAR\u00C7AAL"), "F_Uzunluk|UZUNLUK", TX("F_SayiyaCevir|SAYIYA\u00C7EV\u0130R"), _
        "F_Yil|YIL", "F_Ay|AY", TX("F_Gun|G\u00DCN"), TX("F_BugunFark|BUG\u00DCN: ge\u00E7en g\u00FCn"), TX("F_TarihFarki|ETAR\u0130HL\u0130: iki tarih fark\u0131"), _
        "F_Yuvarla|YUVARLA", TX("F_Pay|Toplam i\u00E7indeki pay"), TX("F_YuzdeDegisim|Y\u00FCzde de\u011Fi\u015Fim"), TX("F_Sira|S\u0131ra: b\u00FCy\u00FCkten k\u00FC\u00E7\u00FC\u011Fe"), "F_YurumeToplam|Birikimli toplam", _
        TX("F_DegereCevir|Form\u00FClleri de\u011Fere \u00E7evir"), _
        TX("Otopano_Tara|1. Dosyalar\u0131 tara"), TX("Otopano_BirlestirVePano|2. Birle\u015Ftir ve pano kur"), TX("Otopano_Pano|Yaln\u0131zca panoyu yenile"), _
        TX("S_SiraylaEkle|S\u0131rayla form\u00FCl ekle"), TX("S_CiktiYeri|\u00C7\u0131kt\u0131 yeri: sa\u011Fa veya ayr\u0131 sayfa"), "S_SenaryoKaydet|Senaryoyu kaydet", TX("S_SenaryoCalistir|Senaryo \u00E7al\u0131\u015Ft\u0131r"), TX("S_KaydiSifirla|Kayd\u0131 s\u0131f\u0131rla"), _
        "G_Yaz|Yazarak grafik iste", TX("G_Onerilen|Grafik listesi (hepsi, s\u00FCz\u00FClebilir)"), "G_Dilimleyici|Dilimleyici ekle", TX("G_Kpi|KPI kart\u0131 ekle"), TX("G_GrafikListesi|Grafikleri gizle veya a\u00E7"), "G_YerImiKaydet|Yer imi kaydet", TX("G_YerImiAc|Yer imi a\u00E7"), "G_Yenile|Panoyu yenile", TX("G_Iliski|Tablolar aras\u0131 ili\u015Fki"), _
        TX("F_Eposta|E-posta ay\u0131kla"), TX("F_Telefon|Telefon ay\u0131kla"), TX("F_Link|Link ay\u0131kla"), TX("F_SayiAyikla|Say\u0131 ay\u0131kla"), TX("F_Arasi|\u0130ki i\u015Faret aras\u0131n\u0131 al"), "F_Maske|Veriyi maskele", _
        TX("F_TurkceOnar|Bozuk T\u00FCrk\u00E7e karakter onar"), TX("F_Temizle|TEM\u0130Z + KIRP"), TX("F_YerineKoy|YER\u0130NEKOY"), TX("F_BuyukTr|T\u00FCrk\u00E7e b\u00FCy\u00FCk harf"), TX("F_KucukTr|T\u00FCrk\u00E7e k\u00FC\u00E7\u00FCk harf"), TX("F_DuzgunTr|T\u00FCrk\u00E7e kelime ba\u015F\u0131 b\u00FCy\u00FCk"), TX("F_SifirTamamla|Ba\u015Ftaki s\u0131f\u0131r\u0131 tamamla"), TX("F_SayiYazi|Say\u0131y\u0131 yaz\u0131ya \u00E7evir"), "F_TarihOnar|Tarih onar", _
        TX("F_Caprazara|\u00C7APRAZARA"), TX("F_YinelenenSay|Tekrar say\u0131s\u0131 (E\u011EERSAY)"), TX("F_EsitMi|\u0130ki s\u00FCtun ayn\u0131 m\u0131 (\u00D6ZDE\u015E)"), TX("F_Aralik|Aral\u0131\u011Fa g\u00F6re not ver (i\u00E7 i\u00E7e E\u011EER)"), _
        TX("F_Ceyrek|\u00C7eyrek"), TX("F_Hafta|Hafta numaras\u0131"), TX("F_HaftaGunu|HAFTANING\u00DCN\u00DC"), TX("F_AySonu|SER\u0130AY: ay sonu"), TX("F_AyEkle|SER\u0130TAR\u0130H: ay ekle"), TX("F_IsGunu|TAM\u0130\u015EG\u00DCN\u00DC: i\u015F g\u00FCn\u00FC fark\u0131"), _
        "F_Mutlak|MUTLAK", "F_Tamsayi|TAMSAYI", "F_YukariYuvarla|YUKARIYUVARLA", TX("F_AsagiYuvarla|A\u015EA\u011EIYUVARLA"), "F_Mod|MOD: kalan", TX("F_ArtiYuzde|Y\u00FCzde ekle veya d\u00FC\u015F"), _
        "F_Medyan|ORTANCA", "F_StdSapma|STDSAPMA", TX("F_AltToplam|ALTTOPLAM: s\u00FCzgece duyarl\u0131"), _
        TX("X_KirpYerinde|Se\u00E7imde bo\u015Fluklar\u0131 sil"), TX("X_SayiyaYerinde|Se\u00E7imde metni say\u0131ya \u00E7evir"), TX("X_TariheYerinde|Se\u00E7imde metni tarihe \u00E7evir"), TX("X_TurkceYerinde|Se\u00E7imde T\u00FCrk\u00E7e karakter onar"), TX("X_AsagiDoldur|Birle\u015Ftirilmi\u015Fleri \u00E7\u00F6z, a\u015Fa\u011F\u0131 doldur"), TX("X_BosSatirSil|Bo\u015F sat\u0131rlar\u0131 sil"), TX("X_BosSutunSil|Bo\u015F s\u00FCtunlar\u0131 sil"), TX("X_BaslikTemizle|Ba\u015Fl\u0131klar\u0131 temizle"), _
        "X_YinelenenVurgula|Yinelenenleri renkle vurgula", TX("X_BenzersizListe|Benzersiz liste \u00E7\u0131kar"), TX("X_ListeKarsilastir|\u0130ki listeyi kar\u015F\u0131la\u015Ft\u0131r"), TX("X_SatirRenklendir|Sat\u0131rlar\u0131 s\u0131rayla renklendir"), _
        TX("X_SayfalaraBol|De\u011Fere g\u00F6re sayfalara b\u00F6l"), TX("X_PivotAc|Pivotu a\u00E7 (uzun bi\u00E7im)"), TX("X_TarihAraligi|Tarih aral\u0131\u011F\u0131 olu\u015Ftur"), "X_VeriProfili|Veri profili", _
        "X_DenetimRaporu|Denetim raporu", TX("X_FormulluSec|Form\u00FCll\u00FC h\u00FCcreleri se\u00E7"), TX("X_HataliSec|Hatal\u0131 form\u00FClleri se\u00E7"), TX("X_TutarsizSec|Tutars\u0131z form\u00FClleri se\u00E7"), TX("X_SabitSec|Sabit de\u011Ferleri se\u00E7"), TX("X_BosSec|Bo\u015F h\u00FCcreleri se\u00E7"), TX("X_MetinSayiSec|Metin kay\u0131tl\u0131 say\u0131lar\u0131 se\u00E7"), TX("X_GizliSayfalarAc|Gizli sayfalar\u0131 a\u00E7"), _
        TX("X_RengeGoreSay|Renge g\u00F6re say ve topla"), TX("X_Madde|Madde i\u015Fareti ekle"), TX("X_PdfAktar|Sayfay\u0131 PDF yap"), _
        "G_Etkilesim|Tooltip, drillthrough, yer imi: nerede olsun", "G_Detay|Detaya git (drillthrough)", "G_YerImiSil|Yer imi sil")
End Function


Private Function MenuGroups() As Variant
    MenuGroups = MergeLists(MenuGroupsBase(), KatalogGroups())
End Function


Private Function MenuGroupsBase() As Variant
    MenuGroupsBase = Array("Grafik ve pano|43|51", TX("Etkile\u015Fimler|113|115"), "Analiz|146|146", TX("K\u00FCp ve ar\u015Fiv|147|154"), "Finans|138|141", "Pano kur (dosyalardan)|35|37", TX("S\u0131rayla ekle ve senaryo|38|42"), _
        TX("Arama ve ko\u015Fullu hesap|0|5"), "Arama: ek|67|70", TX("Mant\u0131k|6|7"), TX("Toplam sat\u0131r\u0131|8|13"), TX("Toplam sat\u0131r\u0131: ek|83|85"), _
        "Metin|14|23", "Metin: ek|58|66", TX("Ay\u0131klama ve maskeleme|52|57"), _
        "Tarih|24|28", "Tarih: ek|71|76", TX("Say\u0131|29|33"), TX("Say\u0131: ek|77|82"), _
        TX("Metin: kelime ve i\u015Faret|116|121"), TX("Mant\u0131k: ek|122|125"), TX("Say\u0131: s\u00FCtun hesab\u0131|126|131"), TX("Tarih: ad ve i\u015F g\u00FCn\u00FC|132|137"), TX("\u0130statistik sat\u0131r\u0131|142|145"), TX("Temizleme (se\u00E7im)|86|93"), TX("Kar\u015F\u0131la\u015Ft\u0131rma ve renk|94|97"), TX("\u00D6zet ve d\u00F6n\u00FC\u015Ft\u00FCrme|98|101"), TX("Form\u00FCl denetimi|102|109"), "Pratik|110|112")
End Function


Public Sub Otoformul_Liste()
    Dim x As Boolean
    x = PickFromList()
End Sub


Private Function PickFromList() As Boolean
    ' Excel soru kutusu 1024 karakterle sinirli: once grup, sonra komut
    Dim items As Variant, groups As Variant, i As Long, s As String, ans As String, n As Long, p As Variant, g As Variant, first As Long, last As Long
    items = CommandList()
    groups = MenuGroups()
    Dim nG As Long, vis As Variant
    groups = MergedGroups()
    nG = UBound(groups) + 1
    For i = 0 To UBound(groups)
        g = Split(groups(i), "|")
        s = s & (i + 1) & " = " & LX(CStr(g(0))) & vbCrLf
    Next i
    If Not AskTextUI(LX("Hangi grup?") & vbCrLf & vbCrLf & s, "", ans) Then Exit Function
    If Not IsDigitsOnly(ans) Then Exit Function
    n = CLng(ans)
    If n < 1 Or n > nG Then Exit Function
    g = Split(groups(n - 1), "|")
    vis = Split(g(1), ",")
    s = ""
    For i = 0 To UBound(vis)
        p = Split(items(CLng(vis(i))), "|")
        s = s & (i + 1) & " = " & p(1) & vbCrLf
    Next i
    If Not AskTextUI(LX(CStr(g(0))) & vbCrLf & vbCrLf & s, "", ans) Then Exit Function
    If Not IsDigitsOnly(ans) Then Exit Function
    n = CLng(ans)
    If n < 1 Or n > UBound(vis) + 1 Then Exit Function
    p = Split(items(CLng(vis(n - 1))), "|")
    RunCommand CStr(p(0))
    PickFromList = True
End Function


Public Sub Auto_Open()
    BuildMenu
End Sub


Public Sub Auto_Close()
    RemoveMenu
    On Error Resume Next
    Application.OnKey "^+q"
    On Error GoTo 0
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


Private Sub AddGroup(ByVal root As Object, ByVal caption As String, ByVal idList As String, ByVal items As Variant)
    Dim g As Object, i As Long, p As Variant, b As Object, ids As Variant
    ids = Split(idList, ",")
    Set g = root.Controls.Add(Type:=10, Temporary:=True)
    g.Caption = LX(caption)
    For i = 0 To UBound(ids)
        p = Split(items(CLng(ids(i))), "|")
        Set b = g.Controls.Add(Type:=1, Temporary:=True)
        b.Caption = p(1)
        b.OnAction = "'" & ThisWorkbook.Name & "'!" & p(0)
        b.Style = 2
    Next i
End Sub


Private Sub BuildMenu()
    Dim m As Object, items As Variant, b As Object, gr As Variant, gp As Variant, k As Long
    RemoveMenu
    items = CommandList()
    On Error Resume Next
    Set m = Application.CommandBars("Worksheet Menu Bar").Controls.Add(Type:=10, Temporary:=True)
    m.Caption = "Otopano"
    m.Tag = MENU_TAG
    Set b = m.Controls.Add(Type:=1, Temporary:=True)
    b.Caption = LX("Ne yapmak istiyorsun? (Ctrl+Shift+Q)")
    b.OnAction = "'" & ThisWorkbook.Name & "'!X_KomutAra"
    b.Style = 2
    gr = MergedGroups()
    For k = 0 To UBound(gr)
        gp = Split(gr(k), "|")
        AddGroup m, CStr(gp(0)), CStr(gp(1)), items
    Next k
    Set b = m.Controls.Add(Type:=1, Temporary:=True)
    b.Caption = LX(TX("Form\u00FClleri de\u011Fere \u00E7evir"))
    b.OnAction = "'" & ThisWorkbook.Name & "'!F_DegereCevir"
    b.Style = 2
    Set b = m.Controls.Add(Type:=1, Temporary:=True)
    b.Caption = TX("T\u00FCrk\u00E7e / English")
    b.OnAction = "'" & ThisWorkbook.Name & "'!X_Dil"
    b.Style = 2
    Set b = m.Controls.Add(Type:=1, Temporary:=True)
    b.Caption = LX(TX("B\u00FCt\u00FCn komutlar"))
    b.OnAction = "'" & ThisWorkbook.Name & "'!Otoformul_Liste"
    b.Style = 2
    Application.OnKey "^+q", "'" & ThisWorkbook.Name & "'!X_KomutAra"
    On Error GoTo 0
End Sub

' Aktif tabloyu okur, her sutunun turunu, toplama bicimini ve degerlerini cikarir
Private Function ProfileActive() As Boolean
    Dim dzAt As Long
    Dim t As TableCtx, keep As String, region As Object, arr As Variant, nC As Long, nR As Long, c As Long, r As Long, data As Variant, voteC As Long, voteD As Long
    If Not GoToSource() Then Exit Function
    keep = mOutMode
    mOutMode = "right"
    If Not GetTable(t) Then
        mOutMode = keep
        Exit Function
    End If
    mOutMode = keep
    If t.hdrRow = 0 Then
        Say LX(TX("Tablonun ilk sat\u0131r\u0131nda ba\u015Fl\u0131klar olmal\u0131."))
        Exit Function
    End If
    Set mPWs = t.ws
    mPHdr = t.hdrRow
    mPFirst = t.firstRow
    mPLast = t.lastRow
    mPCol1 = t.firstCol
    nC = t.lastCol - t.firstCol + 1
    nR = t.lastRow - t.firstRow + 1
    If nR < 1 Then
        Say LX(TX("Ba\u015Fl\u0131\u011F\u0131n alt\u0131nda veri yok."))
        Exit Function
    End If
    Set region = t.ws.Range(t.ws.Cells(t.firstRow, t.firstCol), t.ws.Cells(t.lastRow, t.lastCol))
    If region.Cells.Count = 1 Then
        ReDim arr(1 To 1, 1 To 1)
        arr(1, 1) = region.Value
    Else
        arr = region.Value
    End If
    ReDim data(1 To nR, 1 To nC)
    For r = 1 To nR
        For c = 1 To nC
            data(r, c) = NormCell(arr(r, c))
        Next c
    Next r
    mPN = nC
    ReDim mPNames(1 To nC)
    ReDim mPKind(1 To nC)
    ReDim mPSum(1 To nC)
    ReDim mPUniq(1 To nC)
    ReDim mPOrd(1 To nC)
    ReDim mPVals(1 To nC)
    ReDim mPMin(1 To nC)
    ReDim mPMax(1 To nC)
    GroupVotes data, nR, nC, voteC, voteD
    For c = 1 To nC
        ' Duz tablodaki deger sutunlari az cesitli olsa da (her ay ayni plan) olcudur
        ProfileOne t, data, c, nR, voteC, voteD, IIf(dzAt > 0, K_NUM, 0)
        If InStr(t.ws.Name, T2(TX(" (d\u00FCz)"), " (tidy)")) > 0 And mPNames(c) = T2(TX("D\u00F6nem"), "Period") Then dzAt = c
    Next c
    ProfileActive = True
End Function


Private Sub ProfileOne(ByRef t As TableCtx, ByRef data As Variant, ByVal c As Long, ByVal nR As Long, ByVal voteC As Long, ByVal voteD As Long, ByVal fk As Long)
    Dim info As ColInfo
    info.Nm = CStr(t.ws.Cells(t.hdrRow, t.firstCol + c - 1).Text)
    If Len(info.Nm) = 0 Then info.Nm = TX("S\u00FCtun ") & c
    ConvertColumn data, c, nR, info, voteC, voteD, False, fk
    mPNames(c) = info.Nm
    mPKind(c) = info.Kind
    mPSum(c) = info.AggSum
    mPUniq(c) = info.Uniq
    mPOrd(c) = info.Ordered
    mPMin(c) = info.MinV
    mPMax(c) = info.MaxV
    If Left$(info.Nm, 1) = "_" Then mPKind(c) = K_TEXT
    If mPKind(c) = K_CAT And info.Uniq <= 500 Then mPVals(c) = DistinctJoined(data, c, nR)
End Sub


' Panom sayfasindayken komut calisirsa panonun kaynak tablosuna doner
Private Function GoToSource() As Boolean
    Dim wsA As Object, wsH As Object, wsS As Object
    Set wsA = Application.ActiveSheet
    If Left$(wsA.Name, 5) <> "Panom" Then
        GoToSource = True
        Exit Function
    End If
    Set wsH = FindInBook(wsA, "Panom_Hesap")
    If Not wsH Is Nothing Then
        If Len(CStr(wsH.Range("A1").Value)) > 0 Then Set wsS = FindInBook(wsA, CStr(wsH.Range("A1").Value))
    End If
    If wsS Is Nothing Then
        Say LX(TX("\u00D6nce veri tablosunda bir h\u00FCcreye t\u0131kla."))
        Exit Function
    End If
    wsS.Activate
    wsS.Range(CStr(wsH.Range("A2").Value)).Select
    GoToSource = True
End Function


Private Function DistinctJoined(ByRef data As Variant, ByVal c As Long, ByVal nR As Long) As String
    Dim seen As Object, r As Long, s As String, out As String, n As Long
    Set seen = NewSet()
    For r = 1 To nR
        If Not IsEmpty(data(r, c)) Then
            s = CStr(data(r, c))
            If IndexGet(seen, s) = 0 Then
                n = n + 1
                IndexPut seen, s, n
                out = out & s & vbLf
            End If
        End If
    Next r
    DistinctJoined = out
End Function


Private Function ProfileIndex(ByVal nm As String) As Long
    Dim c As Long
    For c = 1 To mPN
        If FoldTr(mPNames(c)) = FoldTr(nm) Then
            ProfileIndex = c
            Exit Function
        End If
    Next c
End Function


' ---------- Yazidan grafik: Turkce istek cozumleme ----------

Public Function SuffixOk(ByVal rest As String) As Boolean
    Dim s As String
    s = rest
    If Len(s) = 0 Then
        SuffixOk = True
        Exit Function
    End If
    If InStr("|i|u|a|e|ya|ye|yi|yu|in|un|nin|nun|da|de|ta|te|nda|nde|dan|den|tan|ten|ndan|nden|na|ne|si|su|sini|sunu|sina|sine|suna|sinda|sinde|sunda|ki|li|lu|lik|luk|lar|ler|lari|leri|larin|lerin|lara|lere|larda|lerde|lardan|lerden|", "|" & s & "|") > 0 Then SuffixOk = True
End Function


Public Function TokHit(ByVal tok As String, ByVal target As String) As Long
    Dim m As Long
    If Len(tok) = 0 Or Len(target) = 0 Then Exit Function
    If tok = target Then
        TokHit = 3
        Exit Function
    End If
    If Left$(tok, Len(target)) = target And Len(target) >= 2 Then
        If SuffixOk(Mid$(tok, Len(target) + 1)) Then
            TokHit = 2
            Exit Function
        End If
    End If
    If Left$(target, Len(tok)) = tok And Len(tok) >= 4 And Len(tok) >= Len(target) - 3 Then
        TokHit = 1
        Exit Function
    End If
    m = Len(tok)
    If Len(target) < m Then m = Len(target)
    If m >= 5 Then
        If EditDistance(tok, target, 1) <= 1 Then TokHit = 1
    End If
End Function


Private Function GroupHit(ByVal group As String, ByVal tok As String) As Boolean
    Dim p As Variant, i As Long
    p = Split(group, " ")
    For i = 0 To UBound(p)
        If TokHit(tok, CStr(p(i))) >= 2 Then
            GroupHit = True
            Exit Function
        End If
    Next i
End Function


Private Function ConceptGroups(ByVal dimension As Boolean) As Variant
    If dimension Then
        ConceptGroups = Array("sehir il city lokasyon konum", "bolge region alan", "urun product mal", "kategori category grup tur tip", "musteri customer cari", "kanal channel", "magaza sube store branch", "personel calisan departman temsilci")
    Else
        ConceptGroups = Array("ciro satis gelir hasilat tutar revenue sales amount turnover", "kar kazanc profit karlilik", "maliyet gider harcama masraf cost expense", "adet adedi miktar quantity qty sayi unit", "fiyat price birim", "maas ucret salary", "yas age", "puan skor score not")
    End If
End Function


Private Function ColumnScore(ByVal nm As String, ByRef toks As Variant, ByRef used() As Boolean, ByVal dimension As Boolean) As Long
    Dim parts As Variant, i As Long, j As Long, h As Long, best As Long, g As Variant, k As Long, inGroup As Boolean
    parts = NameTokens(nm)
    If UBound(parts) < 0 Then Exit Function
    For j = 0 To UBound(parts)
        If Len(parts(j)) > 1 And parts(j) <> "tl" And parts(j) <> "try" And parts(j) <> "usd" And parts(j) <> "eur" Then
            For i = 0 To UBound(toks)
                If Not used(i) Then
                    h = TokHit(CStr(toks(i)), CStr(parts(j)))
                    If h > 0 Then
                        If h * 2 > best Then best = h * 2
                    End If
                End If
            Next i
        End If
    Next j
    g = ConceptGroups(dimension)
    For k = 0 To UBound(g)
        inGroup = False
        For j = 0 To UBound(parts)
            If GroupHit(CStr(g(k)), CStr(parts(j))) Then inGroup = True
        Next j
        If inGroup Then
            For i = 0 To UBound(toks)
                If Not used(i) Then
                    If GroupHit(CStr(g(k)), CStr(toks(i))) Then
                        If best < 3 Then best = 3
                    End If
                End If
            Next i
        End If
    Next k
    ColumnScore = best
End Function


Private Sub MarkColumnWords(ByVal nm As String, ByRef toks As Variant, ByRef used() As Boolean, ByVal dimension As Boolean)
    Dim parts As Variant, i As Long, j As Long, g As Variant, k As Long, inGroup As Boolean
    parts = NameTokens(nm)
    For i = 0 To UBound(toks)
        If Not used(i) Then
            For j = 0 To UBound(parts)
                If Len(parts(j)) > 1 Then
                    If TokHit(CStr(toks(i)), CStr(parts(j))) > 0 Then used(i) = True
                End If
            Next j
        End If
    Next i
    g = ConceptGroups(dimension)
    For k = 0 To UBound(g)
        inGroup = False
        For j = 0 To UBound(parts)
            If GroupHit(CStr(g(k)), CStr(parts(j))) Then inGroup = True
        Next j
        If inGroup Then
            For i = 0 To UBound(toks)
                If Not used(i) Then
                    If GroupHit(CStr(g(k)), CStr(toks(i))) Then used(i) = True
                End If
            Next i
        End If
    Next k
End Sub


Private Function GrainWord(ByVal tok As String) As String
    If TokHit(tok, "gunluk") = 3 Or TokHit(tok, "gun") >= 2 Or tok = "day" Or tok = "daily" Or tok = "days" Then
        GrainWord = "day"
    ElseIf TokHit(tok, "haftalik") = 3 Or TokHit(tok, "hafta") >= 2 Or tok = "week" Or tok = "weekly" Or tok = "weeks" Then
        GrainWord = "week"
    ElseIf TokHit(tok, "aylik") = 3 Or TokHit(tok, "ay") >= 2 Or tok = "month" Or tok = "monthly" Or tok = "months" Then
        GrainWord = "month"
    ElseIf TokHit(tok, "ceyreklik") = 3 Or TokHit(tok, "ceyrek") >= 2 Or tok = "quarter" Or tok = "quarterly" Or tok = "quarters" Then
        GrainWord = "quarter"
    ElseIf TokHit(tok, "yillik") = 3 Or TokHit(tok, "senelik") = 3 Or TokHit(tok, "yil") >= 2 Or TokHit(tok, "sene") >= 2 Or tok = "year" Or tok = "yearly" Or tok = "annual" Or tok = "years" Then
        GrainWord = "year"
    End If
End Function


Private Function FirstDateCol() As Long
    Dim c As Long
    For c = 1 To mPN
        If mPKind(c) = K_DATE And mPUniq(c) > 1 Then
            FirstDateCol = c
            Exit Function
        End If
    Next c
End Function


Private Function BestMeasure() As Long
    Dim c As Long, score As Double, best As Double
    best = -1
    For c = 1 To mPN
        If mPKind(c) = K_NUM And mPUniq(c) > 1 Then
            score = RpMeasureScore(c)
            If score > best Then
                best = score
                BestMeasure = c
            End If
        End If
    Next c
End Function


' Hata veya bos donerse spec.Kind bostur. Tek sayi istendiyse Kind = "single".
Private Function ParseChartText(ByVal txt As String, ByRef sp As GSpec) As String
    Dim t3 As String, toks As Variant, n As Long, i As Long, used() As Boolean, t1 As String, t2 As String, agg As String, grain As String, typeW As String, dist As Boolean, trend As Boolean, forceLine As Boolean, forceBar As Boolean, dateC As Long
    Dim c As Long, dimScore() As Long, numScore() As Long, bestN As Long, bestD As Long, mCol As Long, d1 As Long, d2 As Long, s As Long, vals As Variant, j As Long, unknown As String, keyParts As Variant, f As String, stopWords As String, m2 As Long, yMin As Long, yMax As Long
    toks = NameTokens(txt)
    n = UBound(toks)
    If n < 0 Then
        ParseChartText = LX(TX("Bir \u015Fey yazmad\u0131n."))
        Exit Function
    End If
    ReDim used(0 To n)
    dateC = FirstDateCol()
    stopWords = " a an and the by per of for in on to with ve veya ile icin gore bazinda bazli bazi bir her olarak gibi olan olsun yap yapin ciz goster gosterin getir getirin istiyorum lutfen bana grafik grafigi grafigini tablo tablosu rapor raporu nasil ne kadar hangi degeri deger var mi mu acaba biraz sadece tum butun da de ta te basina baslik show me give chart graph plot draw please what is are how much which each all value values from "
    If dateC > 0 Then
        yMin = Year(mPMin(dateC))
        yMax = Year(mPMax(dateC))
    End If
    For i = 0 To n
        t1 = CStr(toks(i))
        t2 = ""
        If i < n Then t2 = CStr(toks(i + 1))
        Select Case t1
            Case "ortalama", "ortalamasi", "ort", "avg", "average", "mean"
                agg = "mean"
                used(i) = True
            Case "toplam", "toplami", "sum", "total", "toplasin", "topla", "toplayin"
                If Len(agg) = 0 Then agg = "sum"
                used(i) = True
            Case "maksimum", "max", "maks", "maximum", "highest"
                agg = "max"
                used(i) = True
            Case "minimum", "min", "lowest"
                agg = "min"
                used(i) = True
            Case "kac", "sayisi", "sayilari", "kayit", "count", "records", "rows"
                agg = "count"
                used(i) = True
            Case "pay", "payi", "paylari", "oran", "orani", "yuzde", "yuzdesi", "share", "pasta", "percent", "percentage", "pie"
                typeW = "share"
                used(i) = True
            Case "iliski", "iliskisi", "korelasyon", "karsi", "karsilastir", "relationship", "correlation", "vs", "versus", "against"
                typeW = "scatter"
                used(i) = True
            Case "histogram", "frekans", "frequency"
                typeW = "hist"
                used(i) = True
            Case "dagilim", "dagilimi", "dagilimini", "distribution", "spread"
                dist = True
                used(i) = True
            Case "isi", "capraz", "matris", "heatmap", "heat", "matrix", "cross"
                typeW = "heat"
                used(i) = True
            Case "harita", "haritasi", "haritada", "haritali", "map"
                typeW = "map"
                used(i) = True
            Case "cizgi", "line"
                forceLine = True
                used(i) = True
            Case "cubuk", "bar", "column"
                forceBar = True
                used(i) = True
            Case "trend", "zaman", "gelisim", "seyir", "time"
                If dateC > 0 Then
                    trend = True
                    used(i) = True
                End If
            Case "en"
                If t2 = "yuksek" Or t2 = "buyuk" Or t2 = "cok" Then
                    used(i) = True
                    used(i + 1) = True
                    t3 = ""
                    If i + 1 < n Then t3 = CStr(toks(i + 2))
                    If Len(t3) > 0 And OnlyDigits(t3) Then
                        sp.Top = CLng(t3)
                        used(i + 2) = True
                    ElseIf t2 <> "cok" Then
                        agg = "max"
                    End If
                ElseIf t2 = "dusuk" Or t2 = "kucuk" Then
                    agg = "min"
                    used(i) = True
                    used(i + 1) = True
                ElseIf OnlyDigits(t2) And Len(t2) > 0 Then
                    sp.Top = CLng(t2)
                    used(i) = True
                    used(i + 1) = True
                End If
            Case "ilk", "top"
                If OnlyDigits(t2) And Len(t2) > 0 Then
                    sp.Top = CLng(t2)
                    used(i) = True
                    used(i + 1) = True
                End If
            Case Else
                If dateC > 0 And Len(t1) = 4 And OnlyDigits(t1) Then
                    If CLng(t1) >= yMin And CLng(t1) <= yMax Then
                        sp.Years = sp.Years & t1 & ";"
                        used(i) = True
                        If Left$(t2, 3) = "yil" Or Left$(t2, 4) = "sene" Then used(i + 1) = True
                    End If
                End If
        End Select
    Next i
    ' Tablodaki degerler: Marmara, Ege'de
    For c = 1 To mPN
        If mPKind(c) = K_CAT And Not mPOrd(c) And Len(mPVals(c)) > 0 Then
            vals = Split(mPVals(c), vbLf)
            For j = 0 To UBound(vals)
                If Len(vals(j)) > 0 Then
                    keyParts = NameTokens(CStr(vals(j)))
                    If UBound(keyParts) >= 0 Then
                        For i = 0 To n
                            If Not used(i) And i + UBound(keyParts) <= n Then
                                If ValueMatches(toks, i, keyParts) And Not WordIsColumn(CStr(toks(i))) Then
                                    If Len(sp.WhereCol) = 0 Or sp.WhereCol = mPNames(c) Then
                                        sp.WhereCol = mPNames(c)
                                        sp.WhereVals = sp.WhereVals & vals(j) & ";"
                                        For s = 0 To UBound(keyParts)
                                            used(i + s) = True
                                        Next s
                                    End If
                                End If
                            End If
                        Next i
                    End If
                End If
            Next j
        End If
    Next c
    ' Zaman kelimeleri
    If dateC > 0 Then
        For i = 0 To n
            If Not used(i) Then
                f = GrainWord(CStr(toks(i)))
                If Len(f) > 0 Then
                    If Len(grain) = 0 Then grain = f
                    used(i) = True
                End If
            End If
        Next i
    End If
    For i = 0 To n
        If Not used(i) And InStr(stopWords, " " & toks(i) & " ") > 0 Then used(i) = True
    Next i
    ' Sutunlar
    ReDim numScore(1 To mPN)
    ReDim dimScore(1 To mPN)
    For c = 1 To mPN
        If mPKind(c) = K_NUM Then numScore(c) = ColumnScore(mPNames(c), toks, used, False)
    Next c
    For c = 1 To mPN
        If numScore(c) > bestN Then
            bestN = numScore(c)
            mCol = c
        End If
    Next c
    For c = 1 To mPN
        If numScore(c) > 0 And c <> mCol And m2 = 0 Then m2 = c
    Next c
    For c = 1 To mPN
        If numScore(c) > 0 Then MarkColumnWords mPNames(c), toks, used, False
    Next c
    For c = 1 To mPN
        If mPKind(c) = K_CAT Then dimScore(c) = ColumnScore(mPNames(c), toks, used, True)
    Next c
    For c = 1 To mPN
        If dimScore(c) > bestD Then bestD = dimScore(c)
    Next c
    For c = 1 To mPN
        If dimScore(c) > 0 And dimScore(c) >= IIf(bestD < 3, bestD, 3) Then
            If FirstWordPos(mPNames(c), toks) >= 0 Then
                If d1 = 0 Then
                    d1 = c
                ElseIf FirstWordPos(mPNames(c), toks) < FirstWordPos(mPNames(d1), toks) Then
                    d2 = d1
                    d1 = c
                ElseIf d2 = 0 Then
                    d2 = c
                End If
            End If
        End If
    Next c
    For c = 1 To mPN
        If dimScore(c) > 0 Then MarkColumnWords mPNames(c), toks, used, True
    Next c
    For i = 0 To n
        If Not used(i) Then unknown = unknown & toks(i) & " "
    Next i
    If mCol = 0 And d1 = 0 And Len(grain) = 0 And Not trend And Len(typeW) = 0 And Not dist And Len(agg) = 0 And Len(sp.Years) = 0 And Len(sp.WhereCol) = 0 Then
        ParseChartText = LX(TX("Bu c\u00FCmleden bir s\u00FCtun \u00E7\u0131karamad\u0131m: ")) & Trim$(unknown)
        Exit Function
    End If
    ' Karar
    If agg = "count" Then
        sp.Y = ""
    ElseIf mCol > 0 Then
        sp.Y = mPNames(mCol)
    ElseIf BestMeasure() > 0 Then
        sp.Y = mPNames(BestMeasure())
        sp.Note = LX(TX("De\u011Fer belirtmedin, ")) & sp.Y & LX(TX(" se\u00E7ildi."))
    End If
    If Len(agg) > 0 And agg <> "count" Then
        sp.Agg = agg
    ElseIf Len(sp.Y) > 0 Then
        If mPSum(ProfileIndex(sp.Y)) Then sp.Agg = "sum" Else sp.Agg = "mean"
    Else
        sp.Agg = "count"
    End If
    If Len(Trim$(unknown)) > 0 Then sp.Note = sp.Note & IIf(Len(sp.Note) > 0, " ", "") & LX(TX("Kullanamad\u0131\u011F\u0131m kelimeler: ")) & Trim$(unknown) & "."
    If typeW = "map" And GeoColumnFor(d1) > 0 Then
        sp.Kind = "map"
        sp.X = mPNames(GeoColumnFor(d1))
        If sp.Agg <> "mean" And sp.Agg <> "count" Then sp.Agg = "sum"
    ElseIf typeW = "scatter" And mCol > 0 And m2 > 0 Then
        sp.Kind = "scatter"
        If FirstWordPos(mPNames(m2), toks) < FirstWordPos(mPNames(mCol), toks) Then
            sp.X = mPNames(m2)
            sp.Y = mPNames(mCol)
        Else
            sp.X = mPNames(mCol)
            sp.Y = mPNames(m2)
        End If
    ElseIf (typeW = "hist" Or dist) And d1 = 0 And Len(grain) = 0 And Not trend And Len(sp.Y) > 0 Then
        sp.Kind = "hist"
        sp.X = sp.Y
    ElseIf (typeW = "heat" Or (Len(grain) = 0 And Not trend And Not forceLine)) And d2 > 0 Then
        sp.Kind = "heat"
        sp.X = mPNames(d1)
        sp.X2 = mPNames(d2)
    ElseIf (Len(grain) > 0 Or trend Or forceLine) And dateC > 0 Then
        sp.Kind = "line"
        sp.X = mPNames(dateC)
        If Len(grain) = 0 Then grain = AutoGrainName(mPMin(dateC), mPMax(dateC))
        sp.Grain = grain
        If d1 > 0 Then sp.X2 = mPNames(d1)
        sp.AsColumn = ((grain = "year" Or grain = "quarter") And Not forceLine) Or forceBar
    ElseIf d1 > 0 Then
        If (typeW = "share" Or dist) And (sp.Agg = "sum" Or sp.Agg = "count") Then sp.Kind = "share" Else sp.Kind = "bar"
        sp.X = mPNames(d1)
    Else
        sp.Kind = "single"
    End If
End Function


Private Function AutoGrainName(ByVal a As Double, ByVal b As Double) As String
    Dim span As Double
    span = b - a
    If span <= 62 Then
        AutoGrainName = "day"
    ElseIf span <= 200 Then
        AutoGrainName = "week"
    ElseIf span <= 1200 Then
        AutoGrainName = "month"
    ElseIf span <= 3000 Then
        AutoGrainName = "quarter"
    Else
        AutoGrainName = "year"
    End If
End Function


Private Function ValueMatches(ByRef toks As Variant, ByVal i As Long, ByRef parts As Variant) As Boolean
    Dim j As Long, t1 As String, p As String
    For j = 0 To UBound(parts)
        t1 = CStr(toks(i + j))
        p = CStr(parts(j))
        If t1 <> p Then
            If j < UBound(parts) Or Len(p) < 3 Then Exit Function
            If Left$(t1, Len(p)) <> p Then Exit Function
            If Not SuffixOk(Mid$(t1, Len(p) + 1)) Then Exit Function
        End If
    Next j
    ValueMatches = True
End Function


Private Function WordIsColumn(ByVal tok As String) As Boolean
    Dim c As Long, parts As Variant, j As Long
    For c = 1 To mPN
        parts = NameTokens(mPNames(c))
        For j = 0 To UBound(parts)
            If TokHit(tok, CStr(parts(j))) >= 2 Then
                WordIsColumn = True
                Exit Function
            End If
        Next j
    Next c
End Function


Private Function FirstWordPos(ByVal nm As String, ByRef toks As Variant) As Long
    Dim parts As Variant, i As Long, j As Long, g As Variant, k As Long
    FirstWordPos = 9999
    parts = NameTokens(nm)
    For i = 0 To UBound(toks)
        For j = 0 To UBound(parts)
            If TokHit(CStr(toks(i)), CStr(parts(j))) > 0 Then
                If i < FirstWordPos Then FirstWordPos = i
            End If
        Next j
    Next i
    g = ConceptGroups(True)
    For k = 0 To UBound(g)
        For j = 0 To UBound(parts)
            If GroupHit(CStr(g(k)), CStr(parts(j))) Then
                For i = 0 To UBound(toks)
                    If GroupHit(CStr(g(k)), CStr(toks(i))) Then
                        If i < FirstWordPos Then FirstWordPos = i
                    End If
                Next i
            End If
        Next j
    Next k
End Function


Private Function AggName(ByVal a As String) As String
    Select Case a
        Case "sum": AggName = LX("Toplam")
        Case "mean": AggName = LX("Ortalama")
        Case "max": AggName = LX(TX("En y\u00FCksek"))
        Case "min": AggName = LX(TX("En d\u00FC\u015F\u00FCk"))
        Case Else: AggName = LX(TX("Kay\u0131t say\u0131s\u0131"))
    End Select
End Function


Private Function ValueCaption(ByRef sp As GSpec) As String
    If Len(sp.Y) = 0 Or sp.Agg = "count" Then
        ValueCaption = LX(TX("Kay\u0131t say\u0131s\u0131"))
    Else
        ValueCaption = AggName(sp.Agg) & " " & sp.Y
    End If
End Function


Private Function GrainLabel(ByVal g As String) As String
    Select Case g
        Case "day": GrainLabel = LX(TX("G\u00FCnl\u00FCk"))
        Case "week": GrainLabel = LX(TX("Haftal\u0131k"))
        Case "month": GrainLabel = LX(TX("Ayl\u0131k"))
        Case "quarter": GrainLabel = LX(TX("\u00C7eyreklik"))
        Case Else: GrainLabel = LX(TX("Y\u0131ll\u0131k"))
    End Select
End Function


Private Function SpecText(ByRef sp As GSpec) As String
    Dim s As String
    Select Case sp.Kind
        Case "k2"
            s = K2SpecText(sp)
        Case "line"
            s = GrainLabel(sp.Grain) & " " & ValueCaption(sp)
            If Len(sp.X2) > 0 Then s = s & ", " & sp.X2 & TX(" baz\u0131nda")
        Case "bar"
            s = ValueCaption(sp) & ", " & sp.X & TX(" baz\u0131nda")
            If sp.Top > 0 Then s = s & LX(", ilk ") & sp.Top
        Case "share"
            s = ValueCaption(sp) & LX(TX(" pay\u0131, ")) & sp.X & TX(" baz\u0131nda")
        Case "map"
            s = ValueCaption(sp) & ", " & sp.X & LX(TX(" haritas\u0131"))
        Case "heat"
            s = ValueCaption(sp) & ", " & sp.X & " ve " & sp.X2
        Case "scatter"
            s = sp.X & " ile " & sp.Y & LX(TX(" ili\u015Fkisi"))
        Case "hist"
            s = sp.X & LX(TX(" da\u011F\u0131l\u0131m\u0131"))
        Case Else
            s = ValueCaption(sp)
    End Select
    If Len(sp.WhereVals) > 0 Then s = s & " (" & TrimSemi(sp.WhereVals) & ")"
    If Len(sp.Years) > 0 Then s = s & " (" & TrimSemi(sp.Years) & ")"
    SpecText = s
End Function


Private Function TrimSemi(ByVal s As String) As String
    If Right$(s, 1) = ";" Then s = Left$(s, Len(s) - 1)
    TrimSemi = Replace(s, ";", ", ")
End Function


' ---------- Uretilebilir grafiklerin tamami ----------

Private Sub AddS(ByRef list() As GSpec, ByRef n As Long, ByVal kind As String, ByVal x As String, ByVal x2 As String, ByVal y As String, ByVal agg As String, ByVal grain As String, ByVal asCol As Boolean)
    If n >= UBound(list) Then Exit Sub
    n = n + 1
    list(n).Kind = kind
    list(n).X = x
    list(n).X2 = x2
    list(n).Y = y
    list(n).Agg = agg
    list(n).Grain = grain
    list(n).AsColumn = asCol
End Sub


Public Function GrainsFor(ByVal span As Double) As String
    Dim g As String
    If span <= 400 Then g = g & "day;"
    If span >= 14 And span <= 1500 Then g = g & "week;"
    If span >= 40 Then g = g & "month;"
    If span >= 120 Then g = g & "quarter;"
    If span >= 300 Then g = g & "year;"
    If Len(g) = 0 Then g = "day;"
    GrainsFor = g
End Function


' Once varsayilan hesaplar, sonra digerleri: panoda en cok istenen ustte
Private Function EnumSpecs(ByRef list() As GSpec) As Long
    Dim n As Long, c As Long, i As Long, j As Long, dateC As Long, g As Variant, gi As Long, v As Long, nV As Long, ms() As Long, ags() As String, a As Variant, k As Long, d(1 To 200) As Long, nD As Long, m(1 To 200) As Long, nM As Long, yy As String, pass As Long
    ReDim list(1 To 20000)
    For c = 1 To mPN
        If mPKind(c) = K_CAT And mPUniq(c) >= 2 And nD < 200 Then
            nD = nD + 1
            d(nD) = c
        ElseIf mPKind(c) = K_NUM And mPUniq(c) > 1 And nM < 200 Then
            nM = nM + 1
            m(nM) = c
        End If
    Next c
    RankMeasures m, nM
    SortByUniq d, nD
    ' Deger ve hesap ikilileri
    ReDim ms(0 To nM * 4 + 1)
    ReDim ags(0 To nM * 4 + 1)
    a = Array("sum", "mean", "max", "min")
    For i = 1 To nM
        nV = nV + 1
        ms(nV) = m(i)
        ags(nV) = IIf(mPSum(m(i)), "sum", "mean")
    Next i
    nV = nV + 1
    ms(nV) = 0
    ags(nV) = "count"
    For i = 1 To nM
        For k = 0 To 3
            If a(k) <> IIf(mPSum(m(i)), "sum", "mean") Then
                nV = nV + 1
                ms(nV) = m(i)
                ags(nV) = a(k)
            End If
        Next k
    Next i
    dateC = FirstDateCol()
    If dateC > 0 Then
        g = Split(GrainsFor(mPMax(dateC) - mPMin(dateC)), ";")
        For v = 1 To nV
            If ms(v) > 0 Then yy = mPNames(ms(v)) Else yy = ""
            For gi = 0 To UBound(g) - 1
                AddS list, n, "line", mPNames(dateC), "", yy, ags(v), CStr(g(gi)), False
                AddS list, n, "line", mPNames(dateC), "", yy, ags(v), CStr(g(gi)), True
            Next gi
        Next v
        For v = 1 To nV
            If ms(v) > 0 Then yy = mPNames(ms(v)) Else yy = ""
            For gi = 0 To UBound(g) - 1
                For i = 1 To nD
                    If mPUniq(d(i)) <= 30 Then AddS list, n, "line", mPNames(dateC), mPNames(d(i)), yy, ags(v), CStr(g(gi)), False
                Next i
            Next gi
        Next v
    End If
    For v = 1 To nV
        If ms(v) > 0 Then yy = mPNames(ms(v)) Else yy = ""
        For i = 1 To nD
            AddS list, n, "bar", mPNames(d(i)), "", yy, ags(v), "", False
        Next i
    Next v
    For v = 1 To nV
        If ags(v) = "count" Or ags(v) = "sum" Then
            If ms(v) = 0 Then
                pass = 1
            ElseIf mPMin(ms(v)) >= 0 Then
                pass = 1
            Else
                pass = 0
            End If
            If pass = 1 Then
                If ms(v) > 0 Then yy = mPNames(ms(v)) Else yy = ""
                For i = 1 To nD
                    If mPUniq(d(i)) <= 60 Then AddS list, n, "share", mPNames(d(i)), "", yy, ags(v), "", False
                Next i
            End If
        End If
    Next v
    For v = 1 To nV
        If ms(v) > 0 Then yy = mPNames(ms(v)) Else yy = ""
        For i = 1 To nD - 1
            For j = i + 1 To nD
                If mPUniq(d(i)) <= 200 And mPUniq(d(j)) <= 200 Then AddS list, n, "heat", mPNames(d(i)), mPNames(d(j)), yy, ags(v), "", False
            Next j
        Next i
    Next v
    For i = 1 To nM - 1
        For j = i + 1 To nM
            AddS list, n, "scatter", mPNames(m(i)), "", mPNames(m(j)), "", "", False
        Next j
    Next i
    For i = 1 To nM
        AddS list, n, "hist", mPNames(m(i)), "", "", "", "", False
    Next i
    K2Enum list, n
    EnumSpecs = n
End Function


Private Sub RankMeasures(ByRef m() As Long, ByVal n As Long)
    Dim i As Long, j As Long, v As Long
    For i = 2 To n
        v = m(i)
        j = i - 1
        Do While j >= 1
            If MeasureScore(m(j)) >= MeasureScore(v) Then Exit Do
            m(j + 1) = m(j)
            j = j - 1
        Loop
        m(j + 1) = v
    Next i
End Sub


Private Function MeasureScore(ByVal c As Long) As Double
    MeasureScore = RpMeasureScore(c)
End Function


Private Function KindLabel(ByRef sp As GSpec) As String
    Select Case sp.Kind
        Case "k2": KindLabel = K2Label(sp.K)
        Case "line": KindLabel = IIf(sp.AsColumn, LX(TX("S\u00FCtun")), LX(TX("\u00C7izgi")))
        Case "bar": KindLabel = LX(TX("\u00C7ubuk"))
        Case "share": KindLabel = "Pay"
        Case "map": KindLabel = LX("Harita")
        Case "heat": KindLabel = LX(TX("Is\u0131 tablosu"))
        Case "scatter": KindLabel = LX(TX("Da\u011F\u0131l\u0131m"))
        Case Else: KindLabel = "Histogram"
    End Select
End Function


Private Function KindWords(ByRef sp As GSpec) As String
    Select Case sp.Kind
        Case "k2": KindWords = FoldTr(K2Def(sp.K)(2))
        Case "line": KindWords = IIf(sp.AsColumn, "sutun zaman", "cizgi zaman trend gelisim")
        Case "bar": KindWords = "cubuk karsilastirma"
        Case "share": KindWords = "pay oran yuzde pasta"
        Case "map": KindWords = "harita turkiye il"
        Case "heat": KindWords = "isi capraz matris"
        Case "scatter": KindWords = "dagilim iliski korelasyon"
        Case Else: KindWords = "histogram dagilim frekans"
    End Select
End Function


Public Function SynonymsOf(ByVal nm As String) As String
    Dim parts As Variant, g As Variant, k As Long, j As Long, pass As Long, out As String
    parts = NameTokens(nm)
    For pass = 0 To 1
        g = ConceptGroups(pass = 1)
        For k = 0 To UBound(g)
            For j = 0 To UBound(parts)
                If GroupHit(CStr(g(k)), CStr(parts(j))) Then
                    out = out & " " & g(k)
                    Exit For
                End If
            Next j
        Next k
    Next pass
    SynonymsOf = out
End Function


Private Function SpecHay(ByRef sp As GSpec) As String
    SpecHay = FoldTr(SpecText(sp) & " " & KindLabel(sp)) & " " & KindWords(sp) & SynCached(sp.X) & SynCached(sp.X2) & SynCached(sp.Y) & SynCached(sp.Y2)
End Function


Private Function SpecKey(ByRef sp As GSpec) As String
    SpecKey = sp.Kind & vbTab & sp.X & vbTab & sp.X2 & vbTab & sp.Y & vbTab & sp.Agg & vbTab & sp.Grain & vbTab & IIf(sp.AsColumn, "1", "0") & vbTab & sp.K & vbTab & sp.Y2 & vbTab & sp.X3
End Function


Private Function SpecFromKey(ByVal key As String, ByRef sp As GSpec) As Boolean
    Dim p As Variant
    p = Split(key, vbTab)
    If UBound(p) <> 6 And UBound(p) < 8 Then Exit Function
    ResetSpec sp
    If UBound(p) >= 8 Then
        sp.K = p(7)
        sp.Y2 = p(8)
        If UBound(p) >= 9 Then sp.X3 = p(9)
        If Len(sp.Y2) > 0 Then
            If ProfileIndex(sp.Y2) = 0 Then Exit Function
        End If
    End If
    sp.Kind = p(0)
    sp.X = p(1)
    sp.X2 = p(2)
    sp.Y = p(3)
    sp.Agg = p(4)
    sp.Grain = p(5)
    sp.AsColumn = (p(6) = "1")
    If Len(sp.X) > 0 Then
        If ProfileIndex(sp.X) = 0 Then Exit Function
    End If
    If Len(sp.X2) > 0 Then
        If ProfileIndex(sp.X2) = 0 Then Exit Function
    End If
    If Len(sp.Y) > 0 Then
        If ProfileIndex(sp.Y) = 0 Then Exit Function
    End If
    SpecFromKey = True
End Function


' Grafikle anahtari eslestiren gizli sayfa
Private Function MapSheet(ByVal wb As Object) As Object
    Dim ws As Object
    Set ws = FindInBook(wb.Worksheets(1), "Panom_Harita")
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = "Panom_Harita"
        ws.Visible = 0
    End If
    Set MapSheet = ws
End Function


Private Sub MapPut(ByVal wb As Object, ByVal key As String, ByVal chartName As String, ByVal ptName As String)
    Dim ws As Object, r As Long
    Set ws = MapSheet(wb)
    r = 1
    Do While Len(CStr(ws.Cells(r, 1).Value)) > 0
        r = r + 1
    Loop
    ws.Cells(r, 1).Value = "'" & key
    ws.Cells(r, 2).Value = "'" & chartName
    ws.Cells(r, 3).Value = "'" & ptName
End Sub


Private Sub MapClean(ByVal wb As Object)
    ' Elle silinen grafiklerin kayitlari temizlenir
    Dim ws As Object, wsP As Object, r As Long, co As Object
    Set ws = MapSheet(wb)
    Set wsP = FindInBook(wb.Worksheets(1), "Panom")
    r = 1
    Do While Len(CStr(ws.Cells(r, 1).Value)) > 0
        r = r + 1
    Loop
    For r = r - 1 To 1 Step -1
        If Len(CStr(ws.Cells(r, 2).Value)) > 0 Then
            Set co = Nothing
            On Error Resume Next
            Set co = wsP.ChartObjects(CStr(ws.Cells(r, 2).Value))
            On Error GoTo 0
            If co Is Nothing Then ws.Rows(r).Delete
        End If
    Next r
End Sub


Private Function FoldFormula(ByVal ref As String) As String
    Dim f As String, p As Variant, i As Long
    f = ref
    p = Array(304, "i", 73, "i", 305, "i", 350, "s", 351, "s", 286, "g", 287, "g", 220, "u", 252, "u", 214, "o", 246, "o", 199, "c", 231, "c")
    For i = 0 To UBound(p) Step 2
        f = "SUBSTITUTE(" & f & ",""" & ChrW$(p(i)) & """,""" & p(i + 1) & """)"
    Next i
    FoldFormula = "LOWER(" & f & ")"
End Function


Private Sub WriteValues(ByVal ws As Object, ByVal col As Long, ByVal r0 As Long, ByVal items As Variant)
    Dim i As Long
    For i = 0 To UBound(items)
        ws.Cells(r0 + i, col).Value = "'" & items(i)
    Next i
End Sub


Private Function UniqueJoined(ByRef cur As String, ByVal item As String) As String
    If Len(item) = 0 Then
        UniqueJoined = cur
    ElseIf InStr(vbLf & cur, vbLf & item & vbLf) > 0 Then
        UniqueJoined = cur
    Else
        UniqueJoined = cur & item & vbLf
    End If
End Function


Private Function GrainsText(ByVal g As String) As String
    If Len(g) = 0 Then Exit Function
    GrainsText = GrainLabel(g)
End Function


Public Sub BuildListSheet(ByVal wb As Object)
    Dim list() As GSpec, n As Long, i As Long, ws As Object, arr As Variant, m As Long, r As Long, kinds As String, ys As String, dims As String, ags As String, f As String, cut As Boolean, flt(1 To 4) As Long, c As Long, lst As String, q As Variant, j As Long, all0 As String
    ListProgress T2(TX("Grafik listesi 2/4: olas\u0131 grafikler say\u0131l\u0131yor\u2026"), TX("Chart list 2/4: counting possible charts\u2026"))
    n = EnumSpecs(list)
    If n = 0 Then
        Say LX(TX("Bu tablodan grafik \u00FCretilemiyor. Tablonun bir say\u0131 veya kategori s\u00FCtunu olmal\u0131."))
        Exit Sub
    End If
    cut = (n >= UBound(list))
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    Set ws = FindInBook(wb.Worksheets(1), "Panom_Liste")
    If Not ws Is Nothing Then ws.Delete
    Application.DisplayAlerts = True
    MapSheet wb
    MapClean wb
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = "Panom_Liste"
    ReDim arr(1 To n, 1 To 10)
    For i = 1 To n
        If i Mod 500 = 1 Then
            ListProgress T2("Grafik listesi 3/4: ", "Chart list 3/4: ") & Format$(i - 1, "#,##0") & " / " & Format$(n, "#,##0") & T2(TX(" grafik yaz\u0131ld\u0131"), " charts written")
        End If
        arr(i, 1) = SpecText(list(i))
        arr(i, 2) = KindLabel(list(i))
        arr(i, 3) = IIf(list(i).Kind = "scatter" Or list(i).Kind = "hist", list(i).X, IIf(Len(list(i).Y) = 0, LX(TX("Kay\u0131t say\u0131s\u0131")), list(i).Y))
        arr(i, 4) = "|" & IIf(list(i).Kind = "bar" Or list(i).Kind = "share" Or list(i).Kind = "heat" Or list(i).Kind = "map", list(i).X, IIf(list(i).Kind = "k2", ListDimOf(list(i)), "")) & "|" & IIf(K2X2IsDate(list(i)), "", list(i).X2) & "|"
        arr(i, 5) = IIf(Len(list(i).Agg) = 0, "", AggName(list(i).Agg))
        arr(i, 6) = GrainsText(list(i).Grain)
        arr(i, 7) = SpecHay(list(i))
        arr(i, 8) = SpecKey(list(i))
        ' 9: suzgec sayaci, formulle dolar
        arr(i, 10) = IIf(list(i).Kind = "bar" Or list(i).Kind = "share" Or list(i).Kind = "heat" Or list(i).Kind = "map", list(i).X, IIf(list(i).Kind = "k2", ListDimOf(list(i)), ""))
        If Len(list(i).X2) > 0 Then arr(i, 10) = arr(i, 10) & IIf(Len(arr(i, 10)) > 0, ", ", "") & list(i).X2
        kinds = UniqueJoined(kinds, CStr(arr(i, 2)))
        ys = UniqueJoined(ys, CStr(arr(i, 3)))
        ags = UniqueJoined(ags, CStr(arr(i, 5)))
    Next i
    For c = 1 To mPN
        If mPKind(c) = K_CAT And mPUniq(c) >= 2 Then dims = UniqueJoined(dims, mPNames(c))
    Next c
    m = 9 + n
    ws.Range(ws.Cells(10, 26), ws.Cells(m, 35)).Value = arr
    ws.Cells(9, 34).Value = 0
    all0 = TX("T\u00FCm\u00FC")
    ws.Cells(6, 37).Value = "'" & all0
    ' Arama: Turkce harfler sadelesir, her kelime aranir
    ws.Cells(1, 37).Formula = "=" & FoldFormula("$C$3")
    For j = 1 To 4
        f = "TRIM(MID(SUBSTITUTE(TRIM($AK$1),"" "",REPT("" "",60))," & ((j - 1) * 60 + 1) & ",60))"
        ws.Cells(1 + j, 38).Formula = "=" & f
        ' Baglaclar bos, sik ekler kisaltilmis
        ws.Cells(1 + j, 37).Formula = "=IF(OR($AL$" & (1 + j) & "=""gore"",$AL$" & (1 + j) & "=""ve"",$AL$" & (1 + j) & "=""ile"",$AL$" & (1 + j) & "=""icin"",$AL$" & (1 + j) & "=""bazinda"",$AL$" & (1 + j) & "=""grafik"",$AL$" & (1 + j) & "=""grafigi""),"""",IF(AND(LEN($AL$" & (1 + j) & ")>5,OR(RIGHT($AL$" & (1 + j) & ",4)=""lere"",RIGHT($AL$" & (1 + j) & ",4)=""lara"")),LEFT($AL$" & (1 + j) & ",LEN($AL$" & (1 + j) & ")-4),IF(AND(LEN($AL$" & (1 + j) & ")>4,OR(RIGHT($AL$" & (1 + j) & ",3)=""ler"",RIGHT($AL$" & (1 + j) & ",3)=""lar"")),LEFT($AL$" & (1 + j) & ",LEN($AL$" & (1 + j) & ")-3),IF(AND(LEN($AL$" & (1 + j) & ")>4,OR(RIGHT($AL$" & (1 + j) & ",2)=""de"",RIGHT($AL$" & (1 + j) & ",2)=""da"",RIGHT($AL$" & (1 + j) & ",2)=""ye"",RIGHT($AL$" & (1 + j) & ",2)=""ya"")),LEFT($AL$" & (1 + j) & ",LEN($AL$" & (1 + j) & ")-2),$AL$" & (1 + j) & "))))"
    Next j
    ws.Cells(1, 38).Formula = "=MAX($AH$9:$AH$" & m & ")"
    ws.Range("B3").Value = "Ara"
    ws.Range("B4").Value = LX(TX("T\u00FCr"))
    ws.Range("B5").Value = LX(TX("De\u011Fer"))
    ws.Range("B6").Value = LX(TX("K\u0131r\u0131l\u0131m"))
    ws.Range("B7").Value = LX("Hesap")
    ws.Range("C4:C7").Value = all0
    ' Her suzgecin listesi
    q = Array(kinds, ys, dims, ags)
    For j = 0 To 3
        lst = all0 & vbLf & q(j)
        Dim parts As Variant, k As Long, cnt As Long
        parts = Split(lst, vbLf)
        cnt = 0
        For k = 0 To UBound(parts)
            If Len(parts(k)) > 0 Then
                cnt = cnt + 1
                ws.Cells(cnt, 39 + j).Value = "'" & parts(k)
            End If
        Next k
        On Error Resume Next
        ws.Cells(4 + j, 3).Validation.Delete
        ws.Cells(4 + j, 3).Validation.Add Type:=3, AlertStyle:=1, Formula1:="=" & ws.Range(ws.Cells(1, 39 + j), ws.Cells(cnt, 39 + j)).Address
        Err.Clear
        On Error GoTo 0
    Next j
    ' Sayac
    ws.Cells(10, 34).Formula = "=AH9+IF(AND(OR($AK$2="""",ISNUMBER(SEARCH($AK$2,AF10))),OR($AK$3="""",ISNUMBER(SEARCH($AK$3,AF10))),OR($AK$4="""",ISNUMBER(SEARCH($AK$4,AF10))),OR($AK$5="""",ISNUMBER(SEARCH($AK$5,AF10))),OR($C$4=$AK$6,AA10=$C$4),OR($C$5=$AK$6,AB10=$C$5),OR($C$6=$AK$6,ISNUMBER(SEARCH(""|""&$C$6&""|"",AC10))),OR($C$7=$AK$6,AD10=$C$7)),1,0)"
    If n > 1 Then ws.Range(ws.Cells(10, 34), ws.Cells(m, 34)).FillDown
    ' Gorunen liste
    ws.Cells(10, 10).Formula = "=IF(ROW()-9>$AL$1,"""",MATCH(ROW()-10,$AH$9:$AH$" & m & ",1))"
    ws.Cells(10, 2).Formula = "=IF($J10="""","""",ROW()-9)"
    ws.Cells(10, 3).Formula = "=IF($J10="""","""",INDEX($Z$10:$Z$" & m & ",$J10))"
    ws.Cells(10, 4).Formula = "=IF($J10="""","""",INDEX($AA$10:$AA$" & m & ",$J10))"
    ws.Cells(10, 5).Formula = "=IF($J10="""","""",INDEX($AB$10:$AB$" & m & ",$J10))"
    ws.Cells(10, 6).Formula = "=IF($J10="""","""",INDEX($AI$10:$AI$" & m & ",$J10)&"""")"
    ws.Cells(10, 7).Formula = "=IF($J10="""","""",INDEX($AD$10:$AD$" & m & ",$J10)&"""")"
    ws.Cells(10, 8).Formula = "=IF($J10="""","""",INDEX($AE$10:$AE$" & m & ",$J10)&"""")"
    ws.Cells(10, 9).Formula = "=IF($J10="""","""",IF(COUNTIF(Panom_Harita!$A$1:$A$5000,INDEX($AG$10:$AG$" & m & ",$J10))>0,""Panoda"",""""))"
    If n > 1 Then ws.Range(ws.Cells(10, 2), ws.Cells(m, 10)).FillDown
    HeaderRowAt ws, 9, 2, Array("No", LX("Grafik"), LX(TX("T\u00FCr")), LX(TX("De\u011Fer")), LX(TX("K\u0131r\u0131l\u0131m")), LX("Hesap"), LX("Zaman"), LX("Durum"))
    ws.Range("E3").Formula = "=$AL$1&"" / " & n & " grafik"""
    ListProgress T2(TX("Grafik listesi 4/4: liste hesaplan\u0131yor ("), "Chart list 4/4: calculating the list (") & Format$(n, "#,##0") & T2(TX(" grafik)\u2026"), TX(" charts)\u2026"))
    ws.Calculate
    FinishListSheet ws, m, cut
    Application.ScreenUpdating = True
End Sub


Private Sub HeaderRowAt(ByVal ws As Object, ByVal r As Long, ByVal c0 As Long, ByVal items As Variant)
    Dim i As Long
    For i = 0 To UBound(items)
        ws.Cells(r, c0 + i).Value = "'" & items(i)
        ws.Cells(r, c0 + i).Font.Bold = True
    Next i
End Sub


Private Sub FinishListSheet(ByVal ws As Object, ByVal m As Long, ByVal cut As Boolean)
    On Error Resume Next
    ws.Range("B1").Value = LX("Grafik listesi")
    ws.Range("B1").Font.Size = 16
    ws.Range("B1").Font.Bold = True
    ws.Range("B2").Value = LX(TX("Ara kutusuna yaz, Enter'a bas: liste azal\u0131r. Sat\u0131rlar\u0131 se\u00E7ip d\u00FC\u011Fmeye bas."))
    If cut Then ws.Range("B2").Value = LX(TX("\u00C7ok fazla s\u00FCtun oldu\u011Fu i\u00E7in ilk 20.000 grafik listelendi. Ara kutusuna yaz, Enter'a bas."))
    ws.Columns(1).ColumnWidth = 1.5
    ws.Columns(2).ColumnWidth = 8
    ws.Columns(3).ColumnWidth = 52
    ws.Columns(4).ColumnWidth = 11
    ws.Columns(5).ColumnWidth = 18
    ws.Columns(6).ColumnWidth = 18
    ws.Columns(7).ColumnWidth = 12
    ws.Columns(8).ColumnWidth = 10
    ws.Columns(9).ColumnWidth = 8
    ws.Columns(10).Hidden = True
    ws.Range(ws.Columns(26), ws.Columns(42)).Hidden = True
    ws.Range("C3:C7").Interior.Color = RGB(255, 249, 219)
    ws.Range("C3:C7").Borders.LineStyle = 1
    ws.Range("B3:B7").Font.Bold = True
    ws.Range("E3").Font.Bold = True
    ws.Range(ws.Cells(9, 2), ws.Cells(9, 9)).Borders(9).LineStyle = 1
    ws.Range(ws.Cells(10, 2), ws.Cells(m, 2)).HorizontalAlignment = -4131
    AddActionButton ws, "dugme_ekle", LX(TX("Se\u00E7ilenleri panoya ekle")), ws.Range("E4").Left, ws.Range("E4").Top, 170, "G_ListeEkle"
    AddActionButton ws, "dugme_cikar", LX(TX("Se\u00E7ilenleri panodan \u00E7\u0131kar")), ws.Range("E6").Left, ws.Range("E6").Top, 170, "G_ListeCikar"
    AddActionButton ws, "dugme_pano", LX("Panoya git"), ws.Range("G4").Left + 20, ws.Range("G4").Top, 90, "G_PanoyaGit"
    ws.Activate
    Application.ActiveWindow.DisplayGridlines = False
    Application.ActiveWindow.FreezePanes = False
    ws.Range("A10").Select
    Application.ActiveWindow.FreezePanes = True
    ws.Range("C3").Select
    On Error GoTo 0
End Sub


Private Sub AddActionButton(ByVal ws As Object, ByVal nm As String, ByVal cap1 As String, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal macroName As String)
    Dim sh As Object
    On Error Resume Next
    ws.Shapes(nm).Delete
    Err.Clear
    Set sh = ws.Shapes.AddShape(5, x, y, w, 24)
    sh.Name = nm
    sh.Fill.ForeColor.RGB = RGB(22, 32, 44)
    sh.Line.Visible = False
    sh.TextFrame2.TextRange.Text = cap1
    sh.TextFrame2.TextRange.Font.Size = 10
    sh.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
    sh.TextFrame2.VerticalAnchor = 3
    sh.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    sh.OnAction = "'" & ThisWorkbook.Name & "'!" & macroName
    On Error GoTo 0
End Sub


Private Sub SortByUniq(ByRef d() As Long, ByVal n As Long)
    Dim i As Long, j As Long, v As Long
    For i = 2 To n
        v = d(i)
        j = i - 1
        Do While j >= 1
            If mPUniq(d(j)) <= mPUniq(v) Then Exit Do
            d(j + 1) = d(j)
            j = j - 1
        Loop
        d(j + 1) = v
    Next i
End Sub


' ---------- Panom: grafik kurma ----------

Private Function BoardSheet(ByVal wb As Object) As Object
    Dim ws As Object
    Set ws = FindInBook(wb.Worksheets(1), "Panom")
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = "Panom"
        On Error Resume Next
        ws.Cells.Interior.Color = RGB(252, 252, 251)
        ws.Range("D1").Value = "Panom"
        ws.Range("D1").Font.Size = 16
        ws.Range("D1").Font.Bold = True
        ws.Columns(1).ColumnWidth = 1
        ws.Columns(2).ColumnWidth = 25
        On Error GoTo 0
    End If
    Set BoardSheet = ws
End Function


Private Function CalcSheet(ByVal wb As Object) As Object
    Dim ws As Object
    Set ws = FindInBook(wb.Worksheets(1), "Panom_Hesap")
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = "Panom_Hesap"
        ws.Visible = 0
    End If
    ws.Range("A1").Value = "'" & mPWs.Name
    ws.Range("A2").Value = "'" & mPWs.Cells(mPHdr, mPCol1).Address
    Set CalcSheet = ws
End Function


' Yil ve ay gibi kirilimlar icin tablonun sagina gizli sutunlar eklenir.
' Pivot onbellegi kurulmadan once bir kez yapilir, boylece butun grafikler ayni onbellegi paylasir ve dilimleyiciye baglanir.
Private Sub EnsureHelpers()
    Dim dateC As Long, ws As Object, lastCol As Long, grains As Variant, i As Long, hdrName As String, L As String, f As String, rng As Object, c As Long
    dateC = FirstDateCol()
    If dateC = 0 Then Exit Sub
    Set ws = mPWs
    lastCol = mPCol1
    Do While Len(CStr(ws.Cells(mPHdr, lastCol).Formula)) > 0
        If Left$(CStr(ws.Cells(mPHdr, lastCol).Value), 1) = "_" Then Exit Sub
        lastCol = lastCol + 1
    Loop
    L = "$" & ColLetters(mPCol1 + dateC - 1) & mPFirst
    grains = Array("day", "week", "month", "quarter", "year")
    For i = 0 To 4
        hdrName = "_" & GrainLabel(CStr(grains(i)))
        Select Case grains(i)
            Case "day"
                f = "YEAR(" & L & ")&""-""&RIGHT(""0""&MONTH(" & L & "),2)&""-""&RIGHT(""0""&DAY(" & L & "),2)"
            Case "week"
                f = "YEAR(" & L & "-WEEKDAY(" & L & ",2)+4)&"" H""&RIGHT(""0""&WEEKNUM(" & L & "-WEEKDAY(" & L & ",2)+4,21),2)"
            Case "month"
                f = "YEAR(" & L & ")&""-""&RIGHT(""0""&MONTH(" & L & "),2)"
            Case "quarter"
                f = "YEAR(" & L & ")&"" Q""&ROUNDUP(MONTH(" & L & ")/3,0)"
            Case Else
                f = "YEAR(" & L & ")"
        End Select
        f = "=IF(" & L & "="""","""",IFERROR(" & f & ",""""))"
        c = lastCol + i
        ws.Cells(mPHdr, c).Value = hdrName
        Set rng = ws.Range(ws.Cells(mPFirst, c), ws.Cells(mPLast, c))
        rng.Cells(1, 1).Formula = f
        If rng.Cells.Count > 1 Then rng.FillDown
        ws.Columns(c).Hidden = True
    Next i
End Sub


Private Function SourceAddress() As String
    Dim c As Long
    c = mPCol1
    Do While Len(CStr(mPWs.Cells(mPHdr, c).Formula)) > 0
        c = c + 1
    Loop
    SourceAddress = "'" & Replace(mPWs.Name, "'", "''") & "'!R" & mPHdr & "C" & mPCol1 & ":R" & mPLast & "C" & (c - 1)
End Function


Private Function CacheFor(ByVal wb As Object, ByVal wsH As Object) As Object
    Dim pt As Object, src As String, wsP As Object, k As Long, host As Object
    src = SourceAddress()
    Set wsP = FindInBook(wsH, "Panom")
    On Error Resume Next
    For k = 1 To 2
        If k = 1 Then Set host = wsH Else Set host = wsP
        For Each pt In host.PivotTables
            If InStr(CStr(pt.SourceData), "'" & mPWs.Name & "'") > 0 Or InStr(CStr(pt.SourceData), mPWs.Name & "!") > 0 Then
                Set CacheFor = pt.PivotCache
                On Error GoTo 0
                Exit Function
            End If
        Next pt
    Next k
    On Error GoTo 0
    Set CacheFor = wb.PivotCaches.Create(SourceType:=1, SourceData:=src)
End Function


Private Function NextPivotCol(ByVal wsH As Object) As Long
    Dim pt As Object, c As Long, m As Long
    m = 1
    On Error Resume Next
    For Each pt In wsH.PivotTables
        c = pt.TableRange2.Column + pt.TableRange2.Columns.Count + 40
        If c > m Then m = c
    Next pt
    ' Yardimci tablolar 3. satirdan baslar, ust uste binmesin
    c = wsH.UsedRange.Column + wsH.UsedRange.Columns.Count + 2
    If c > m Then m = c
    On Error GoTo 0
    NextPivotCol = m
End Function


Private Sub NextSlot(ByVal wsP As Object, ByVal wide As Boolean, ByRef x As Double, ByRef y As Double, ByRef w As Double, ByRef h As Double)
    Dim co As Object, maxB As Double, lastTop As Double, halfUsed As Boolean, leftX As Double, cW As Double
    leftX = 190
    cW = 440
    h = 250
    y = 84
    For Each co In wsP.ChartObjects
        If co.Visible Then
            If co.Top + co.Height > maxB Then
                maxB = co.Top + co.Height
                lastTop = co.Top
            End If
        End If
    Next co
    ' Yeni tur grafikler (agac haritasi gibi) yalniz Shapes icinde gorunebilir
    Dim shA As Object, isCh As Boolean
    On Error Resume Next
    For Each shA In wsP.Shapes
        isCh = False
        isCh = shA.HasChart
        If isCh And shA.Visible Then
            If shA.Top + shA.Height > maxB Then
                maxB = shA.Top + shA.Height
                lastTop = shA.Top
            End If
        End If
    Next shA
    On Error GoTo 0
    ' Panodaki isi tablolari da yer kaplar
    Dim pt As Object, ptB As Double
    On Error Resume Next
    For Each pt In wsP.PivotTables
        If pt.TableRange2.Top + pt.TableRange2.Height > ptB Then ptB = pt.TableRange2.Top + pt.TableRange2.Height
    Next pt
    On Error GoTo 0
    If ptB > maxB Then
        y = ptB + 12
        x = leftX
        If wide Then w = cW * 2 + 8 Else w = cW
        Exit Sub
    End If
    If maxB > 0 Then
        halfUsed = True
        For Each co In wsP.ChartObjects
            If co.Visible And Abs(co.Top - lastTop) < 2 Then
                If co.Left > leftX + 100 Or co.Width > cW + 50 Then halfUsed = False
            End If
        Next co
        If halfUsed And Not wide Then
            x = leftX + cW + 8
            y = lastTop
            w = cW
            Exit Sub
        End If
        y = maxB + 8
    End If
    x = leftX
    If wide Then w = cW * 2 + 8 Else w = cW
End Sub


Private Function AggConst(ByVal a As String) As Long
    Select Case a
        Case "mean": AggConst = -4106
        Case "max": AggConst = -4136
        Case "min": AggConst = -4139
        Case "count": AggConst = -4112
        Case Else: AggConst = -4157
    End Select
End Function


Private Sub AddMeasureField(ByVal pt As Object, ByRef sp As GSpec, ByVal capName As String)
    Dim fieldName As String, pf As Object
    If Len(sp.Y) > 0 And sp.Agg <> "count" Then
        fieldName = sp.Y
    Else
        fieldName = mPNames(1)
    End If
    Set pf = pt.AddDataField(pt.PivotFields(fieldName), capName, AggConst(IIf(Len(sp.Y) = 0, "count", sp.Agg)))
    On Error Resume Next
    pf.NumberFormat = "#,##0"
    On Error GoTo 0
End Sub


Private Function ListHas(ByVal vals As String, ByVal item As String) As Boolean
    Dim p As Variant, i As Long
    p = Split(vals, ";")
    For i = 0 To UBound(p)
        If Len(p(i)) > 0 Then
            If FoldTr(CStr(p(i))) = FoldTr(item) Then
                ListHas = True
                Exit Function
            End If
        End If
    Next i
End Function


Private Sub ApplyWhere(ByVal pt As Object, ByRef sp As GSpec)
    Dim pf As Object, it As Object
    On Error Resume Next
    If Len(sp.WhereCol) > 0 Then
        Set pf = pt.PivotFields(sp.WhereCol)
        If sp.WhereCol <> sp.X And sp.WhereCol <> sp.X2 Then
            pf.Orientation = 3
            pf.EnableMultiplePageItems = True
        End If
        For Each it In pf.PivotItems
            If Not ListHas(sp.WhereVals, it.Name) Then it.Visible = False
        Next it
    End If
    If Len(sp.Years) > 0 Then
        Set pf = pt.PivotFields("_" & GrainLabel("year"))
        pf.Orientation = 3
        pf.EnableMultiplePageItems = True
        For Each it In pf.PivotItems
            If Not ListHas(sp.Years, it.Name) Then it.Visible = False
        Next it
    End If
    On Error GoTo 0
End Sub


Private Sub BuildChartOn(ByVal wb As Object, ByVal wsP As Object, ByVal wsH As Object, ByVal pc As Object, ByRef sp As GSpec, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double)
    Dim pt As Object, cap2 As String, title As String, col As Long, ptype As Long, multi As Boolean, r0 As Long, pages As Long, tname As String, cs As Object
    title = SpecText(sp)
    cap2 = ValueCaption(sp)
    col = NextPivotCol(wsH)
    If Len(sp.WhereCol) > 0 Then pages = pages + 1
    If Len(sp.Years) > 0 Then pages = pages + 1
    tname = "ptM" & (wsP.PivotTables.Count + wsH.PivotTables.Count + 1)
    If sp.Kind = "k2" Then
        K2PivotChart wb, wsP, wsH, pc, sp, x, y, w, h, tname, title, cap2, col
        Exit Sub
    End If
    If sp.Kind = "heat" Then
        r0 = RowAtTop(wsP, y) + 1
        wsP.Cells(r0, 4).Value = "'" & title
        wsP.Cells(r0, 4).Font.Bold = True
        If pages > 0 Then pages = pages + 1
        Set pt = pc.CreatePivotTable(TableDestination:=wsP.Cells(r0 + 1 + pages, 4), TableName:=tname)
    Else
        Set pt = pc.CreatePivotTable(TableDestination:=wsH.Cells(6, col), TableName:=tname)
    End If
    On Error Resume Next
    pt.ColumnGrand = False
    pt.RowGrand = False
    On Error GoTo 0
    Select Case sp.Kind
        Case "line"
            pt.PivotFields("_" & GrainLabel(sp.Grain)).Orientation = 1
            If Len(sp.X2) > 0 Then pt.PivotFields(sp.X2).Orientation = 2
            multi = Len(sp.X2) > 0
            AddMeasureField pt, sp, cap2
            If sp.AsColumn Then ptype = 51 Else ptype = 4
        Case "bar", "share"
            pt.PivotFields(sp.X).Orientation = 1
            AddMeasureField pt, sp, cap2
            If Not mPOrd(ProfileIndex(sp.X)) Then SortTop pt, sp.X, cap2, mPUniq(ProfileIndex(sp.X))
            If sp.Top > 0 Then
                On Error Resume Next
                pt.PivotFields(sp.X).ClearAllFilters
                pt.PivotFields(sp.X).PivotFilters.Add Type:=1, DataField:=pt.DataFields(1), Value1:=sp.Top
                On Error GoTo 0
            End If
            If sp.Kind = "share" Then
                On Error Resume Next
                pt.DataFields(1).Calculation = 8
                pt.DataFields(1).NumberFormat = "0.0%"
                On Error GoTo 0
            End If
            ptype = 57
        Case "heat"
            pt.PivotFields(sp.X).Orientation = 1
            pt.PivotFields(sp.X2).Orientation = 2
            AddMeasureField pt, sp, cap2
            ApplyWhere pt, sp
            On Error Resume Next
            Set cs = pt.DataBodyRange.FormatConditions.AddColorScale(2)
            cs.ColorScaleCriteria(1).FormatColor.Color = RGB(205, 226, 251)
            cs.ColorScaleCriteria(2).FormatColor.Color = RGB(37, 106, 191)
            On Error GoTo 0
            AttachSlicers wb, pt
            mLastPtName = pt.Name
            Exit Sub
    End Select
    ApplyWhere pt, sp
    AddPivotChart wsP, pt, ptype, x, y, w, h, title, multi
    If sp.AsColumn And ptype = 51 Then
        On Error Resume Next
        wsP.ChartObjects(wsP.ChartObjects.Count).Chart.ChartGroups(1).GapWidth = 45
        On Error GoTo 0
    End If
    AttachSlicers wb, pt
    mLastPtName = pt.Name
End Sub


Private Sub AttachSlicers(ByVal wb As Object, ByVal pt As Object)
    Dim i As Long
    On Error Resume Next
    For i = 1 To wb.SlicerCaches.Count
        wb.SlicerCaches(i).PivotTables.AddPivotTable pt
    Next i
    Err.Clear
    On Error GoTo 0
End Sub


' Uzerine gelince ozet gosteren kucuk bilgi isareti; grafik noktalarinda Excel kendi degerini gosterir
Private Sub AddInfoTip(ByVal wsP As Object, ByVal pt As Object, ByVal x As Double, ByVal y As Double, ByVal title As String)
    Dim sh As Object, txt As String
    On Error Resume Next
    wsP.Shapes("ipucu_" & pt.Name).Delete
    Err.Clear
    txt = PivotSummary(pt, title)
    Set sh = wsP.Shapes.AddShape(9, x, y, 16, 16)
    sh.Name = "ipucu_" & pt.Name
    sh.Fill.ForeColor.RGB = RGB(22, 32, 44)
    sh.Line.Visible = False
    sh.TextFrame2.TextRange.Text = "i"
    sh.TextFrame2.TextRange.Font.Size = 9
    sh.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
    sh.TextFrame2.MarginLeft = 0
    sh.TextFrame2.MarginRight = 0
    sh.TextFrame2.MarginTop = 0
    sh.TextFrame2.MarginBottom = 0
    sh.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    sh.AlternativeText = title
    wsP.Hyperlinks.Add Anchor:=sh, Address:="", SubAddress:="'" & wsP.Name & "'!" & sh.TopLeftCell.Address, ScreenTip:=Left$(txt, 250)
    On Error GoTo 0
End Sub


Public Function SummarizeTop(ByRef names() As String, ByRef vals() As Double, ByVal n As Long, ByVal title As String) As String
    Dim used() As Boolean, k As Long, i As Long, best As Long, tot As Double, s As String, posTotal As Boolean
    If n = 0 Then
        SummarizeTop = title
        Exit Function
    End If
    ReDim used(1 To n)
    posTotal = True
    For i = 1 To n
        tot = tot + vals(i)
        If vals(i) < 0 Then posTotal = False
    Next i
    s = title & ". "
    For k = 1 To 3
        If k > n Then Exit For
        best = 0
        For i = 1 To n
            If Not used(i) Then
                If best = 0 Then
                    best = i
                ElseIf vals(i) > vals(best) Then
                    best = i
                End If
            End If
        Next i
        used(best) = True
        If posTotal And tot > 0 And tot <= 1.001 Then
            s = s & names(best) & ": %" & Round(vals(best) / tot * 100, 1)
        Else
            s = s & names(best) & ": " & Format$(vals(best), "#,##0")
            If posTotal And tot > 0 Then s = s & " (%" & Round(vals(best) / tot * 100, 1) & ")"
        End If
        If k < 3 And k < n Then s = s & "; "
    Next k
    SummarizeTop = s
End Function


Private Function PivotSummary(ByVal pt As Object, ByVal title As String) As String
    Dim body As Object, labels As Object, n As Long, r As Long, nm() As String, v() As Double, c As Object
    On Error GoTo Fail
    Set body = pt.DataBodyRange
    If body.Columns.Count > 1 Or body.Rows.Count < 1 Then
        PivotSummary = title
        Exit Function
    End If
    n = body.Rows.Count
    ReDim nm(1 To n)
    ReDim v(1 To n)
    For r = 1 To n
        nm(r) = CStr(body.Cells(r, 1).Offset(0, -1).Text)
        If IsNumeric(body.Cells(r, 1).Value) Then v(r) = CDbl(body.Cells(r, 1).Value)
    Next r
    PivotSummary = SummarizeTop(nm, v, n, title)
    Exit Function
Fail:
    Err.Clear
    PivotSummary = title
End Function


' Dagilim ve histogram PivotTable ile yapilamadigi icin dogrudan tablodan beslenir
Private Sub BuildRawChart(ByVal wsP As Object, ByVal wsH As Object, ByRef sp As GSpec, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double)
    Dim co As Object, ch As Object, cx As Long, cy As Long, ser As Object, src As String, b0 As Long, mn As Double, mx As Double, stepV As Double, i As Long, r As Long, cc As String, ref As String, L As Long
    Set co = wsP.ChartObjects.Add(x, y, w, h)
    Set ch = co.Chart
    ch.PlotVisibleOnly = False
    Do While ch.SeriesCollection.Count > 0
        ch.SeriesCollection(1).Delete
    Loop
    If sp.Kind = "scatter" Then
        cx = mPCol1 + ProfileIndex(sp.X) - 1
        cy = mPCol1 + ProfileIndex(sp.Y) - 1
        ch.ChartType = -4169
        Set ser = ch.SeriesCollection.NewSeries
        ser.XValues = mPWs.Range(mPWs.Cells(mPFirst, cx), mPWs.Cells(mPLast, cx))
        ser.Values = mPWs.Range(mPWs.Cells(mPFirst, cy), mPWs.Cells(mPLast, cy))
        ser.Name = sp.Y
        On Error Resume Next
        ser.MarkerSize = 5
        ser.Format.Fill.ForeColor.RGB = RGB(42, 120, 214)
        ch.Axes(1).HasTitle = True
        ch.Axes(1).AxisTitle.Text = sp.X
        ch.Axes(2).HasTitle = True
        ch.Axes(2).AxisTitle.Text = sp.Y
        On Error GoTo 0
    Else
        L = ProfileIndex(sp.X)
        mn = mPMin(L)
        mx = mPMax(L)
        stepV = NiceBinStep(mx - mn, 12)
        b0 = NextPivotCol(wsH)
        mn = Int(mn / stepV) * stepV
        cc = "'" & Replace(mPWs.Name, "'", "''") & "'!$" & ColLetters(mPCol1 + L - 1) & "$" & mPFirst & ":$" & ColLetters(mPCol1 + L - 1) & "$" & mPLast
        wsH.Cells(3, b0).Value = sp.X
        wsH.Cells(3, b0 + 1).Value = TX("Kay\u0131t")
        i = 0
        Do While mn + i * stepV <= mx And i < 60
            r = 4 + i
            wsH.Cells(r, b0).Value = "'" & Format$(mn + i * stepV, "#,##0.##")
            wsH.Cells(r, b0 + 1).Formula = "=COUNTIFS(" & cc & ","">=" & ValueLit(mn + i * stepV) & """," & cc & ",""<" & ValueLit(mn + (i + 1) * stepV) & """)"
            i = i + 1
        Loop
        ch.ChartType = 51
        Set ser = ch.SeriesCollection.NewSeries
        ser.XValues = wsH.Range(wsH.Cells(4, b0), wsH.Cells(3 + i, b0))
        ser.Values = wsH.Range(wsH.Cells(4, b0 + 1), wsH.Cells(3 + i, b0 + 1))
        ser.Name = TX("Kay\u0131t")
        On Error Resume Next
        ch.ChartGroups(1).GapWidth = 6
        ser.Format.Fill.ForeColor.RGB = RGB(42, 120, 214)
        On Error GoTo 0
    End If
    On Error Resume Next
    ch.HasLegend = False
    ch.HasTitle = True
    ch.ChartTitle.Text = SpecText(sp)
    ch.ChartTitle.Font.Size = 12
    ch.ChartTitle.Font.Bold = True
    On Error GoTo 0
End Sub


Private Function ValueLit(ByVal v As Double) As String
    ' COUNTIFS olcutu bolgesel ayracla okunur
    ValueLit = CStr(v)
End Function


Public Function NiceBinStep(ByVal rangeV As Double, ByVal bins As Long) As Double
    Dim raw As Double, mag As Double, n As Double
    If rangeV <= 0 Then
        NiceBinStep = 1
        Exit Function
    End If
    raw = rangeV / bins
    mag = 10 ^ Int(Log(raw) / Log(10))
    n = raw / mag
    If n <= 1 Then
        NiceBinStep = mag
    ElseIf n <= 2 Then
        NiceBinStep = 2 * mag
    ElseIf n <= 2.5 Then
        NiceBinStep = 2.5 * mag
    ElseIf n <= 5 Then
        NiceBinStep = 5 * mag
    Else
        NiceBinStep = 10 * mag
    End If
End Function


Private Sub PlaceSpec(ByRef sp As GSpec)
    Dim wb As Object, wsP As Object, wsH As Object, pc As Object, x As Double, y As Double, w As Double, h As Double, wide As Boolean, home As Object
    K2MapOffline sp
    Set wb = mPWs.Parent
    Set home = mPWs
    Application.ScreenUpdating = False
    On Error GoTo Fail
    Set wsP = BoardSheet(wb)
    Set wsH = CalcSheet(wb)
    EnsureHelpers
    home.Activate
    If FindInBook(wb.Worksheets(1), "Panom_Ayar") Is Nothing Then AskIxDefaults wb
    Dim cBefore As Long
    cBefore = wsP.ChartObjects.Count
    mLastPtName = ""
    wide = (sp.Kind = "line" Or sp.Kind = "heat")
    If sp.Kind = "k2" Then wide = (K2Def(sp.K)(6) = "1")
    NextSlot wsP, wide, x, y, w, h
    If sp.Kind = "k2" Then
        If K2IsPivot(sp.K) Then
            If sp.K = "lineMark" Or sp.K = "area" Or sp.K = "lineStack" Or sp.K = "area100" Or sp.K = "multiLine" Then
                sp.Grain = "month"
                If mPMax(ProfileIndex(sp.X)) - mPMin(ProfileIndex(sp.X)) < 40 Then sp.Grain = "day"
            End If
            Set pc = CacheFor(wb, wsH)
            BuildChartOn wb, wsP, wsH, pc, sp, x, y, w, h
        Else
            K2Place wsP, wsH, sp, x, y, w, h
        End If
    ElseIf sp.Kind = "scatter" Or sp.Kind = "hist" Then
        BuildRawChart wsP, wsH, sp, x, y, w, h
    Else
        Set pc = CacheFor(wb, wsH)
        BuildChartOn wb, wsP, wsH, pc, sp, x, y, w, h
    End If
    If wsP.ChartObjects.Count > cBefore Then
        MapPut wb, SpecKey(sp), wsP.ChartObjects(wsP.ChartObjects.Count).Name, mLastPtName
        SyncNewChart wb, wsP, wsP.ChartObjects(wsP.ChartObjects.Count), mLastPtName
    Else
        MapPut wb, SpecKey(sp), "", mLastPtName
    End If
    Application.ScreenUpdating = True
    wsP.Activate
    On Error Resume Next
    Application.ActiveWindow.DisplayGridlines = False
    Application.ShowChartTipNames = True
    Application.ShowChartTipValues = True
    On Error GoTo 0
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub


' ---------- Komutlar: grafik ----------

Private Sub ResetSpec(ByRef sp As GSpec)
    sp.Kind = ""
    sp.X = ""
    sp.X2 = ""
    sp.Y = ""
    sp.Agg = ""
    sp.Grain = ""
    sp.Top = 0
    sp.WhereCol = ""
    sp.WhereVals = ""
    sp.Years = ""
    sp.AsColumn = False
    sp.Note = ""
    sp.K = ""
    sp.Y2 = ""
    sp.X3 = ""
End Sub


Public Sub G_Yaz()
    Dim txt As String, sp As GSpec, msg As String, firstTry As String, v As Variant
    If Not ProfileActive() Then Exit Sub
    firstTry = ""
    Do
        If Not AskTextUI(LX(TX("Nas\u0131l bir grafik istiyorsun?")) & vbCrLf & LX(TX("\u00D6rnek: b\u00F6lge baz\u0131nda sat\u0131\u015F, y\u0131llara g\u00F6re ciro, 2024 ayl\u0131k adet, Marmara kanal pay\u0131")), firstTry, txt) Then Exit Sub
        ResetSpec sp
        msg = ParseChartText(txt, sp)
        If Len(msg) > 0 Then
            Say msg & vbCrLf & LX(TX("S\u00FCtunlar: ")) & ColumnListText()
            firstTry = txt
        ElseIf sp.Kind = "single" Then
            ShowSingle sp
            Exit Sub
        Else
            msg = LX(TX("Anlad\u0131\u011F\u0131m: ")) & SpecText(sp) & "."
            If sp.Grain = "year" And sp.Agg = "sum" Then msg = msg & vbCrLf & LX(TX("Sat\u0131rlar y\u0131l i\u00E7inde toplan\u0131r."))
            If Len(sp.Note) > 0 Then msg = msg & vbCrLf & sp.Note
            If AskYesUI(msg & vbCrLf & vbCrLf & LX(TX("Evet: Panom sayfas\u0131na ekle.")) & vbCrLf & LX(TX("Hay\u0131r: Yeniden yazay\u0131m."))) Then
                PlaceSpec sp
                Exit Sub
            End If
            firstTry = txt
        End If
    Loop
End Sub


Private Function ColumnListText() As String
    Dim c As Long, s As String
    For c = 1 To mPN
        If mPKind(c) <> K_ID And mPKind(c) <> K_TEXT Then s = s & mPNames(c) & IIf(c < mPN, ", ", "")
    Next c
    ColumnListText = s
End Function


Public Function AggregateValues(ByRef vals() As Double, ByVal n As Long, ByVal agg As String) As Double
    Dim i As Long, tot As Double, mx As Double, mn As Double
    If n = 0 Then Exit Function
    mx = vals(1)
    mn = vals(1)
    For i = 1 To n
        tot = tot + vals(i)
        If vals(i) > mx Then mx = vals(i)
        If vals(i) < mn Then mn = vals(i)
    Next i
    Select Case agg
        Case "mean": AggregateValues = tot / n
        Case "max": AggregateValues = mx
        Case "min": AggregateValues = mn
        Case "count": AggregateValues = n
        Case Else: AggregateValues = tot
    End Select
End Function


' Kirilim istenmediyse sonucu sayi olarak soyler, filtreleri de uygular
Private Function SingleValue(ByRef sp As GSpec) As Double
    Dim r As Long, n As Long, vals() As Double, cY As Long, cW As Long, cD As Long, ok As Boolean, v As Variant
    ReDim vals(1 To mPLast - mPFirst + 1)
    If Len(sp.Y) > 0 Then cY = mPCol1 + ProfileIndex(sp.Y) - 1
    If Len(sp.WhereCol) > 0 Then cW = mPCol1 + ProfileIndex(sp.WhereCol) - 1
    If Len(sp.Years) > 0 Then cD = mPCol1 + FirstDateCol() - 1
    For r = mPFirst To mPLast
        ok = True
        If cW > 0 Then ok = ListHas(sp.WhereVals, CStr(mPWs.Cells(r, cW).Value))
        If ok And cD > 0 Then
            v = mPWs.Cells(r, cD).Value
            If VarType(v) = vbString Then v = ParseDateText(CStr(v), "dmy")
            If IsEmpty(v) Then
                ok = False
            Else
                ok = ListHas(sp.Years, CStr(Year(CDbl(v))))
            End If
        End If
        If ok Then
            If cY > 0 Then
                v = NormCell(mPWs.Cells(r, cY).Value)
                If VarType(v) = vbString Then v = ParseNum(v, ",")
                If Not IsEmpty(v) Then
                    n = n + 1
                    vals(n) = CDbl(v)
                End If
            Else
                n = n + 1
            End If
        End If
    Next r
    SingleValue = AggregateValues(vals, n, IIf(cY > 0, sp.Agg, "count"))
End Function


Private Sub ShowSingle(ByRef sp As GSpec)
    On Error GoTo Fail
    Say SpecText(sp) & ": " & Format$(SingleValue(sp), "#,##0.##") & IIf(Len(sp.Note) > 0, vbCrLf & sp.Note, "") & vbCrLf & LX(TX("Grafik i\u00E7in k\u0131r\u0131l\u0131m ekle: b\u00F6lge baz\u0131nda, ayl\u0131k gibi."))
    Exit Sub
Fail:
    Oops
End Sub


Public Sub G_Onerilen()
    Dim wb As Object, calcOld As Long
    If Not ProfileActive() Then Exit Sub
    On Error GoTo Fail
    ' Buyuk tabloda ~45 sn surebiliyor (Excel denemesi, 7 Aralik): hesaplama sona birakilir, durum cubugu adim ve sayac gosterir
    calcOld = ListCalcOff()
    ListProgress T2(TX("Grafik listesi 1/4: yard\u0131mc\u0131 hesaplar haz\u0131rlan\u0131yor\u2026"), TX("Chart list 1/4: preparing helper calculations\u2026"))
    Set wb = mPWs.Parent
    CalcSheet wb
    BuildListSheet wb
    ListCalcOn calcOld
    Exit Sub
Fail:
    ListCalcOn calcOld
    Application.ScreenUpdating = True
    Oops
End Sub


' Durum cubugu iletisi; Excel'in donmus gorunmemesi icin olay kuyruguna da sira verir
Private Sub ListProgress(ByVal msg As String)
    On Error Resume Next
    Application.StatusBar = TX("Otopano \u00B7 ") & msg
    DoEvents
End Sub


Private Function ListCalcOff() As Long
    On Error Resume Next
    ListCalcOff = Application.Calculation
    Application.Calculation = -4135
End Function


Private Sub ListCalcOn(ByVal calcOld As Long)
    On Error Resume Next
    If calcOld <> 0 Then Application.Calculation = calcOld
    Application.StatusBar = False
End Sub


Private Function SelectedKeys(ByVal ws As Object) As String
    Dim area As Object, r As Long, idx As Variant, out As String, seen As String, m As Long
    m = ws.Cells(ws.Rows.Count, 26).End(-4162).Row
    For Each area In Application.Selection.Areas
        For r = area.Row To area.Row + area.Rows.Count - 1
            If r >= 10 And InStr("," & seen & ",", "," & r & ",") = 0 Then
                seen = seen & "," & r
                idx = ws.Cells(r, 10).Value
                If Not IsError(idx) Then
                    If Len(CStr(idx)) > 0 Then out = out & ws.Cells(9 + CLng(idx), 33).Value & vbLf
                End If
            End If
        Next r
    Next area
    SelectedKeys = out
End Function


Public Sub G_ListeEkle()
    Dim ws As Object, keys As Variant, i As Long, sp As GSpec, n As Long, sKeys As String, wsMap As Object, added As Long
    On Error GoTo Fail
    Set ws = Application.ActiveSheet
    If ws.Name <> "Panom_Liste" Then Exit Sub
    sKeys = SelectedKeys(ws)
    If Len(sKeys) = 0 Then
        Say LX(TX("Listeden en az bir sat\u0131r se\u00E7."))
        Exit Sub
    End If
    keys = Split(sKeys, vbLf)
    n = UBound(keys)
    If n > 12 Then
        If Not AskYesUI(n & LX(" grafik eklenecek. Devam edilsin mi?")) Then Exit Sub
    End If
    If Not ProfileActive() Then Exit Sub
    For i = 0 To n - 1
        If SpecFromKey(CStr(keys(i)), sp) Then
            PlaceSpec sp
            added = added + 1
        End If
    Next i
    ws.Activate
    ws.Calculate
    Say added & LX(TX(" grafik Panom sayfas\u0131na eklendi."))
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub


Private Sub RemoveByMap(ByVal wb As Object, ByVal key As String)
    Dim m As Object, r As Long, wsP As Object, wsH As Object, chartName As String, ptName As String, pt As Object
    Set m = MapSheet(wb)
    Set wsP = FindInBook(wb.Worksheets(1), "Panom")
    Set wsH = FindInBook(wb.Worksheets(1), "Panom_Hesap")
    r = 1
    Do While Len(CStr(m.Cells(r, 1).Value)) > 0
        If CStr(m.Cells(r, 1).Value) = key Then
            chartName = CStr(m.Cells(r, 2).Value)
            ptName = CStr(m.Cells(r, 3).Value)
            On Error Resume Next
            If Len(chartName) > 0 Then wsP.ChartObjects(chartName).Delete
            If Len(ptName) > 0 Then
                wsP.Shapes("ipucu_" & ptName).Delete
                wsP.Shapes("detay_" & ptName).Delete
                Set pt = Nothing
                Set pt = PivotByName(wsP, wsH, ptName)
                If Not pt Is Nothing Then pt.TableRange2.Clear
            End If
            Err.Clear
            On Error GoTo 0
            m.Rows(r).Delete
        Else
            r = r + 1
        End If
    Loop
End Sub


Public Sub G_ListeCikar()
    Dim ws As Object, keys As Variant, i As Long, sKeys As String
    On Error GoTo Fail
    Set ws = Application.ActiveSheet
    If ws.Name <> "Panom_Liste" Then Exit Sub
    sKeys = SelectedKeys(ws)
    If Len(sKeys) = 0 Then
        Say LX(TX("Listeden en az bir sat\u0131r se\u00E7."))
        Exit Sub
    End If
    keys = Split(sKeys, vbLf)
    For i = 0 To UBound(keys) - 1
        RemoveByMap ws.Parent, CStr(keys(i))
    Next i
    ws.Calculate
    Exit Sub
Fail:
    Oops
End Sub


Public Sub G_PanoyaGit()
    Dim p As Object
    Set p = FindInBook(Application.ActiveSheet, "Panom")
    If p Is Nothing Then
        Say LX(TX("Panom sayfas\u0131 hen\u00FCz yok. Listeden grafik ekle."))
    Else
        p.Activate
    End If
End Sub


Private Function PivotByName(ByVal wsP As Object, ByVal wsH As Object, ByVal nm As String) As Object
    On Error Resume Next
    Set PivotByName = wsH.PivotTables(nm)
    If PivotByName Is Nothing Then Set PivotByName = wsP.PivotTables(nm)
    Err.Clear
    On Error GoTo 0
End Function


' ---------- Etkilesimler: nerede ne olacagi ----------

' Soru cevabi: numara, gecersizse varsayilan
Public Function AnswerNo(ByVal ans As String, ByVal maxN As Long, ByVal def As Long) As Long
    AnswerNo = def
    If IsDigitsOnly(Trim$(ans)) And Len(Trim$(ans)) > 0 Then
        If CLng(Trim$(ans)) >= 1 And CLng(Trim$(ans)) <= maxN Then AnswerNo = CLng(Trim$(ans))
    End If
End Function


Private Sub AskIxDefaults(ByVal wb As Object)
    Dim a As String, tipN As Long, drillN As Long, bmN As Long, ws As Object
    tipN = 1
    drillN = 1
    bmN = 1
    a = "1"
    If AskTextUI(LX("Bu panoda tooltip nerede olsun?") & vbCrLf & LX(TX("1 = T\u00FCm grafiklerde, ayr\u0131nt\u0131l\u0131 (i i\u015Fareti)")) & vbCrLf & LX(TX("2 = Yaln\u0131z Excel'in de\u011Fer ipucu")) & vbCrLf & LX(TX("3 = Grafik grafik se\u00E7ece\u011Fim")), "1", a) Then tipN = AnswerNo(a, 3, 1)
    a = "1"
    If AskTextUI(LX("Drillthrough nerede olsun?") & vbCrLf & LX(TX("1 = T\u00FCm grafiklerde")) & vbCrLf & LX(TX("2 = Hi\u00E7birinde")) & vbCrLf & LX(TX("3 = Grafik grafik se\u00E7ece\u011Fim")), "1", a) Then drillN = AnswerNo(a, 3, 1)
    a = "1"
    If AskTextUI(LX("Yer imleri nerede olsun?") & vbCrLf & LX(TX("1 = Panonun \u00FCst\u00FCnde d\u00FC\u011Fme olarak")) & vbCrLf & LX(TX("2 = Yaln\u0131z men\u00FCde")), "1", a) Then bmN = AnswerNo(a, 2, 1)
    If tipN = 3 Or drillN = 3 Then Say LX(TX("Grafikleri ekledikten sonra men\u00FCdeki Etkile\u015Fimler komutuyla grafik grafik se\u00E7ebilirsin."))
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = "Panom_Ayar"
    SetupAyar ws, IIf(tipN = 2, LX("Basit"), TX("Ayr\u0131nt\u0131l\u0131")), IIf(drillN = 2, LX(TX("Hay\u0131r")), "Evet"), IIf(bmN = 2, LX(TX("Hay\u0131r")), "Evet")
    ws.Visible = -1
End Sub


Private Sub SetupAyar(ByVal ws As Object, ByVal tipDef As String, ByVal drillDef As String, ByVal bmDef As String)
    ws.Range("B1").Value = LX(TX("Etkile\u015Fimler"))
    ws.Range("B3").Value = LX("Yeni grafikte tooltip")
    ws.Range("C3").Value = tipDef
    ws.Range("B4").Value = LX("Yeni grafikte drillthrough")
    ws.Range("C4").Value = drillDef
    ws.Range("B5").Value = LX(TX("Yer imi d\u00FC\u011Fmeleri panoda"))
    ws.Range("C5").Value = bmDef
    ws.Range("B6").Value = LX(TX("Excel fare ipucu (b\u00FCt\u00FCn Excel)"))
    ws.Range("C6").Value = LX(TX("A\u00E7\u0131k"))
    HeaderRowAt ws, 9, 2, Array(LX("Grafik"), "Tooltip", "Drillthrough", LX("Yer imi"), LX("Panoda"))
    On Error Resume Next
    ws.Range("B1").Font.Size = 16
    ws.Range("B1").Font.Bold = True
    ws.Range("B2").Value = LX(TX("H\u00FCcreleri de\u011Fi\u015Ftir, Uygula d\u00FC\u011Fmesine bas. De\u011Fi\u015Fiklik mevcut panoya i\u015Flenir."))
    ws.Columns(1).ColumnWidth = 1.5
    ws.Columns(2).ColumnWidth = 52
    ws.Columns(3).ColumnWidth = 12
    ws.Columns(4).ColumnWidth = 12
    ws.Columns(5).ColumnWidth = 10
    ws.Columns(6).ColumnWidth = 10
    ws.Columns(8).Hidden = True
    ws.Range("K1").Value = TX("Ayr\u0131nt\u0131l\u0131")
    ws.Range("K2").Value = LX("Basit")
    ws.Range("L1").Value = "Evet"
    ws.Range("L2").Value = LX(TX("Hay\u0131r"))
    ws.Range("M1").Value = LX(TX("A\u00E7\u0131k"))
    ws.Range("M2").Value = LX(TX("Kapal\u0131"))
    ws.Range("K:M").EntireColumn.Hidden = True
    ws.Range("C3").Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$K$1:$K$2"
    ws.Range("C4:C5").Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$L$1:$L$2"
    ws.Range("C6").Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$M$1:$M$2"
    ws.Range("C3:C6").Interior.Color = RGB(255, 249, 219)
    AddActionButton ws, "dugme_uygula", LX("Uygula"), ws.Range("E3").Left, ws.Range("E3").Top, 90, "G_AyarUygula"
    AddActionButton ws, "dugme_pano", LX("Panoya git"), ws.Range("E5").Left, ws.Range("E5").Top, 90, "G_PanoyaGit"
    On Error GoTo 0
End Sub


Private Function AyarLast(ByVal ws As Object) As Long
    Dim r As Long
    r = 9
    Do While Len(CStr(ws.Cells(r + 1, 8).Value)) > 0
        r = r + 1
    Loop
    AyarLast = r
End Function


Private Function AyarRowOf(ByVal ws As Object, ByVal chartName As String) As Long
    Dim r As Long
    For r = 10 To AyarLast(ws)
        If CStr(ws.Cells(r, 8).Value) = chartName Then
            AyarRowOf = r
            Exit Function
        End If
    Next r
End Function


Private Function PivotOfChart(ByVal co As Object) As Object
    On Error Resume Next
    Set PivotOfChart = co.Chart.PivotLayout.PivotTable
    Err.Clear
    On Error GoTo 0
End Function


Private Sub AddAyarRow(ByVal ws As Object, ByVal co As Object)
    Dim r As Long, hasPt As Boolean
    r = AyarLast(ws) + 1
    hasPt = Not PivotOfChart(co) Is Nothing
    ws.Cells(r, 8).Value = "'" & co.Name
    ws.Cells(r, 2).Value = "'" & ChartTitleOf(co)
    ws.Cells(r, 3).Value = IIf(hasPt, ws.Range("C3").Value, LX("Basit"))
    ws.Cells(r, 4).Value = IIf(hasPt, ws.Range("C4").Value, LX(TX("Hay\u0131r")))
    ws.Cells(r, 5).Value = "Evet"
    ws.Cells(r, 6).Value = IIf(co.Visible, "Evet", LX(TX("Hay\u0131r")))
    On Error Resume Next
    ws.Cells(r, 3).Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$K$1:$K$2"
    ws.Range(ws.Cells(r, 4), ws.Cells(r, 6)).Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$L$1:$L$2"
    ws.Range(ws.Cells(r, 3), ws.Cells(r, 6)).Interior.Color = RGB(255, 249, 219)
    On Error GoTo 0
End Sub


' Yeni grafik varsayilanlari hemen uygulanir
Private Sub SyncNewChart(ByVal wb As Object, ByVal wsP As Object, ByVal co As Object, ByVal ptName As String)
    Dim ws As Object, pt As Object
    Set ws = FindInBook(wb.Worksheets(1), "Panom_Ayar")
    If ws Is Nothing Then Exit Sub
    AddAyarRow ws, co
    If Len(ptName) = 0 Then Exit Sub
    Set pt = PivotOfChart(co)
    If pt Is Nothing Then Exit Sub
    ApplyChartIx wsP, co, pt, CStr(ws.Range("C3").Value), CStr(ws.Range("C4").Value), True
End Sub


Private Sub ApplyChartIx(ByVal wsP As Object, ByVal co As Object, ByVal pt As Object, ByVal tipMode As String, ByVal drill As String, ByVal shown As Boolean)
    Dim sh As Object
    On Error Resume Next
    wsP.Shapes("detay_" & pt.Name).Delete
    wsP.Shapes("ipucu_" & pt.Name).Delete
    Err.Clear
    On Error GoTo 0
    If Not shown Then Exit Sub
    If tipMode = TX("Ayr\u0131nt\u0131l\u0131") Then AddInfoTip wsP, pt, co.Left + co.Width - 24, co.Top + 5, ChartTitleOf(co)
    If drill = "Evet" Then
        AddDrillShape wsP, pt, co.Left + co.Width - 46, co.Top + 5
    End If
End Sub


Private Sub AddDrillShape(ByVal wsP As Object, ByVal pt As Object, ByVal x As Double, ByVal y As Double)
    Dim sh As Object
    On Error Resume Next
    Set sh = wsP.Shapes.AddShape(9, x, y, 16, 16)
    sh.Name = "detay_" & pt.Name
    sh.Fill.ForeColor.RGB = RGB(42, 120, 214)
    sh.Line.Visible = False
    sh.TextFrame2.TextRange.Text = ">"
    sh.TextFrame2.TextRange.Font.Size = 9
    sh.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(255, 255, 255)
    sh.TextFrame2.MarginLeft = 0
    sh.TextFrame2.MarginRight = 0
    sh.TextFrame2.MarginTop = 0
    sh.TextFrame2.MarginBottom = 0
    sh.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
    sh.OnAction = "'" & ThisWorkbook.Name & "'!G_DetayButon"
    On Error GoTo 0
End Sub


Public Sub G_Etkilesim()
    Dim wb As Object, ws As Object, wsP As Object, co As Object, r As Long, gone As Boolean
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Set wsP = ActiveBoard(wb)
    If wsP Is Nothing Then
        Say LX(TX("\u00D6nce panoya grafik ekle."))
        Exit Sub
    End If
    Set ws = FindInBook(wsP, "Panom_Ayar")
    If ws Is Nothing Then
        AskIxDefaults wb
        Set ws = FindInBook(wsP, "Panom_Ayar")
    End If
    ws.Range("H1").Value = "'" & wsP.Name
    ' Silinen grafiklerin satiri kalkar, yenileri eklenir
    For r = AyarLast(ws) To 10 Step -1
        gone = True
        For Each co In wsP.ChartObjects
            If co.Name = CStr(ws.Cells(r, 8).Value) Then gone = False
        Next co
        If gone Then ws.Rows(r).Delete
    Next r
    For Each co In wsP.ChartObjects
        If AyarRowOf(ws, co.Name) = 0 Then AddAyarRow ws, co
    Next co
    ws.Activate
    Exit Sub
Fail:
    Oops
End Sub


Public Sub G_AyarUygula()
    Dim ws As Object, wsP As Object, r As Long, co As Object, pt As Object, shown As Boolean
    On Error GoTo Fail
    Set ws = Application.ActiveSheet
    If ws.Name <> "Panom_Ayar" Then Exit Sub
    If Len(CStr(ws.Range("H1").Value)) > 0 Then
        Set wsP = FindInBook(ws, CStr(ws.Range("H1").Value))
    Else
        Set wsP = FindInBook(ws, "Panom")
    End If
    If wsP Is Nothing Then Exit Sub
    Application.ScreenUpdating = False
    For r = 10 To AyarLast(ws)
        Set co = Nothing
        On Error Resume Next
        Set co = wsP.ChartObjects(CStr(ws.Cells(r, 8).Value))
        On Error GoTo Fail
        If Not co Is Nothing Then
            shown = (CStr(ws.Cells(r, 6).Value) = "Evet")
            co.Visible = shown
            Set pt = PivotOfChart(co)
            If Not pt Is Nothing Then ApplyChartIx wsP, co, pt, CStr(ws.Cells(r, 3).Value), CStr(ws.Cells(r, 4).Value), shown
        End If
    Next r
    On Error Resume Next
    Application.ShowChartTipNames = (CStr(ws.Range("C6").Value) = LX(TX("A\u00E7\u0131k")))
    Application.ShowChartTipValues = (CStr(ws.Range("C6").Value) = LX(TX("A\u00E7\u0131k")))
    On Error GoTo Fail
    RefreshBmButtons wsP
    Application.ScreenUpdating = True
    wsP.Activate
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub


' Yer imine dahil degilse gorunumu degistirilmez
Private Function ChartInBookmark(ByVal wb As Object, ByVal chartName As String) As Boolean
    Dim ws As Object, r As Long
    ChartInBookmark = True
    Set ws = FindInBook(wb.Worksheets(1), "Panom_Ayar")
    If ws Is Nothing Then Exit Function
    r = AyarRowOf(ws, chartName)
    If r > 0 Then ChartInBookmark = (CStr(ws.Cells(r, 5).Value) <> LX(TX("Hay\u0131r")))
End Function


Private Sub RefreshBmButtons(ByVal wsP As Object)
    Dim wb As Object, ws As Object, a As Object, sh As Object, names As Variant, i As Long, x As Double, w As Double, i2 As Long, show As Boolean
    Set wb = wsP.Parent
    On Error Resume Next
    For i = wsP.Shapes.Count To 1 Step -1
        If Left$(wsP.Shapes(i).Name, 7) = "yerimi_" Then wsP.Shapes(i).Delete
    Next i
    Err.Clear
    Set a = FindInBook(wsP, "Panom_Ayar")
    show = True
    If Not a Is Nothing Then show = (CStr(a.Range("C5").Value) <> LX(TX("Hay\u0131r")))
    Set ws = FindInBook(wsP, "Panom_YerImi")
    If ws Is Nothing Or Not show Then Exit Sub
    names = Split(BookmarkNames(ws), vbLf)
    x = 190
    For i = 0 To UBound(names)
        If Len(names(i)) > 0 Then
            w = 22 + Len(names(i)) * 6
            Set sh = wsP.Shapes.AddShape(5, x, 58, w, 20)
            i2 = i2 + 1
            sh.Name = "yerimi_" & i2
            sh.AlternativeText = names(i)
            sh.Fill.ForeColor.RGB = RGB(255, 255, 255)
            sh.Line.ForeColor.RGB = RGB(120, 125, 130)
            sh.TextFrame2.TextRange.Text = names(i)
            sh.TextFrame2.TextRange.Font.Size = 9
            sh.TextFrame2.TextRange.Font.Fill.ForeColor.RGB = RGB(22, 32, 44)
            sh.TextFrame2.MarginLeft = 2
            sh.TextFrame2.MarginRight = 2
            sh.TextFrame2.MarginTop = 0
            sh.TextFrame2.MarginBottom = 0
            sh.TextFrame2.VerticalAnchor = 3
            sh.TextFrame2.TextRange.ParagraphFormat.Alignment = 2
            sh.OnAction = "'" & ThisWorkbook.Name & "'!G_YerImiButon"
            x = x + w + 6
        End If
    Next i
    On Error GoTo 0
End Sub


Public Sub G_YerImiButon()
    Dim nm As String, sh As Object
    On Error GoTo Fail
    Set sh = Application.ActiveSheet.Shapes(CStr(Application.Caller))
    nm = sh.AlternativeText
    ApplyBookmark Application.ActiveWorkbook, nm
    Exit Sub
Fail:
    Oops
End Sub


Public Sub G_YerImiSil()
    Dim wb As Object, ws As Object, names As Variant, s As String, i As Long, ans As String, k As Long, wsP As Object
    Set wb = Application.ActiveWorkbook
    Set ws = FindInBook(wb.Worksheets(1), "Panom_YerImi")
    If ws Is Nothing Then
        Say LX(TX("Kay\u0131tl\u0131 g\u00F6r\u00FCn\u00FCm yok."))
        Exit Sub
    End If
    names = Split(BookmarkNames(ws), vbLf)
    For i = 0 To UBound(names)
        If Len(names(i)) > 0 Then s = s & (i + 1) & " = " & names(i) & vbCrLf
    Next i
    If Len(s) = 0 Then Exit Sub
    If Not AskTextUI(LX(TX("Hangi g\u00F6r\u00FCn\u00FCm silinsin?")) & vbCrLf & vbCrLf & s, "", ans) Then Exit Sub
    If Not IsDigitsOnly(ans) Or Len(ans) = 0 Then Exit Sub
    k = CLng(ans) - 1
    If k < 0 Or k > UBound(names) Then Exit Sub
    DeleteBookmarkRows ws, CStr(names(k))
    Set wsP = ActiveBoard(wb)
    If Not wsP Is Nothing Then RefreshBmButtons wsP
End Sub


' ---------- Drillthrough: PivotTable'in kendi detay ozelligi ----------

Private Function ChoosePivot(ByVal wsP As Object) As Object
    Dim co As Object, s As String, n As Long, ans As String, names() As String, pt As Object, nHeat As Long, i As Long
    ReDim names(1 To wsP.ChartObjects.Count + 1)
    For Each co In wsP.ChartObjects
        Set pt = PivotOfChart(co)
        If Not pt Is Nothing Then
            n = n + 1
            names(n) = co.Name
            s = s & n & " = " & Left$(ChartTitleOf(co), 50) & vbCrLf
        End If
    Next co
    On Error Resume Next
    nHeat = wsP.PivotTables.Count
    On Error GoTo 0
    For i = 1 To nHeat
        n = n + 1
        If n > UBound(names) Then ReDim Preserve names(1 To n + 4)
        names(n) = "#" & wsP.PivotTables(i).Name
        s = s & n & TX(" = Is\u0131 tablosu: ") & Left$(CStr(wsP.PivotTables(i).TableRange1.Cells(1, 1).Offset(-1, 0).Text), 40) & vbCrLf
    Next i
    If n = 0 Then
        Say LX(TX("Panoda detay\u0131 a\u00E7\u0131labilen grafik yok. Da\u011F\u0131l\u0131m ve histogram grafikleri PivotTable kullanmad\u0131\u011F\u0131 i\u00E7in detay a\u00E7maz."))
        Exit Function
    End If
    If n = 1 Then
        Set ChoosePivot = PivotFromPick(wsP, names(1))
        Exit Function
    End If
    If Not AskTextUI(LX(TX("Hangi grafi\u011Fin detay\u0131?")) & vbCrLf & vbCrLf & s, "1", ans) Then Exit Function
    If Not IsDigitsOnly(ans) Or Len(ans) = 0 Then Exit Function
    If CLng(ans) < 1 Or CLng(ans) > n Then Exit Function
    Set ChoosePivot = PivotFromPick(wsP, names(CLng(ans)))
End Function


Private Function PivotFromPick(ByVal wsP As Object, ByVal nm As String) As Object
    If Left$(nm, 1) = "#" Then
        Set PivotFromPick = wsP.PivotTables(Mid$(nm, 2))
    Else
        Set PivotFromPick = PivotOfChart(wsP.ChartObjects(nm))
    End If
End Function


Private Sub DrillInto(ByVal pt As Object)
    Dim body As Object, nR As Long, nC As Long, r As Long, c As Long, s As String, ans As String, lbl As String, wsD As Object, i As Long, nm As String
    Set body = pt.DataBodyRange
    If body Is Nothing Then Exit Sub
    nR = body.Rows.Count
    nC = body.Columns.Count
    r = 1
    c = 1
    If nR > 1 Then
        For i = 1 To nR
            If i <= 60 Then s = s & i & " = " & Left$(CStr(body.Cells(i, 1).Offset(0, -1).Text), 24) & IIf(i Mod 2 = 0, vbCrLf, "     ")
        Next i
        If Not AskTextUI(LX(TX("Hangi de\u011Ferin detay\u0131?")) & vbCrLf & vbCrLf & s, "1", ans) Then Exit Sub
        If Not IsDigitsOnly(ans) Or Len(ans) = 0 Then Exit Sub
        r = CLng(ans)
        If r < 1 Or r > nR Then Exit Sub
    End If
    If nC > 1 Then
        s = ""
        For i = 1 To nC
            If i <= 40 Then s = s & i & " = " & Left$(CStr(body.Cells(1, i).Offset(-1, 0).Text), 24) & vbCrLf
        Next i
        If Not AskTextUI(LX(TX("Hangi k\u0131r\u0131l\u0131m?")) & vbCrLf & vbCrLf & s, "1", ans) Then Exit Sub
        If Not IsDigitsOnly(ans) Or Len(ans) = 0 Then Exit Sub
        c = CLng(ans)
        If c < 1 Or c > nC Then Exit Sub
    End If
    lbl = CStr(body.Cells(r, 1).Offset(0, -1).Text)
    If nC > 1 Then lbl = lbl & " " & CStr(body.Cells(1, c).Offset(-1, 0).Text)
    body.Cells(r, c).ShowDetail = True
    Set wsD = Application.ActiveSheet
    ' Yardimci sutunlar cikarilir
    For i = wsD.UsedRange.Columns.Count To 1 Step -1
        If Left$(CStr(wsD.UsedRange.Cells(1, i).Value), 1) = "_" Then wsD.UsedRange.Columns(i).Delete
    Next i
    nm = Left$(LX("Detay ") & CleanSheetName(lbl), 28)
    i = 1
    On Error Resume Next
    wsD.Name = nm
    Do While Err.Number <> 0 And i < 50
        Err.Clear
        i = i + 1
        wsD.Name = nm & " " & i
    Loop
    wsD.Columns.AutoFit
    Err.Clear
    On Error GoTo 0
End Sub


Public Sub G_DetayButon()
    Dim wsP As Object, wsH As Object, nm As String, pt As Object
    On Error GoTo Fail
    Set wsP = Application.ActiveSheet
    nm = Mid$(CStr(Application.Caller), 7)
    Set wsH = FindInBook(wsP, "Panom_Hesap")
    Set pt = FindPivotOnBoard(wsP, wsH, nm)
    If pt Is Nothing Then Exit Sub
    DrillInto pt
    Exit Sub
Fail:
    Oops
End Sub


Private Function FindPivotOnBoard(ByVal wsP As Object, ByVal wsH As Object, ByVal nm As String) As Object
    Dim co As Object, pt As Object
    If Not wsH Is Nothing Then Set FindPivotOnBoard = PivotByName(wsP, wsH, nm)
    If Not FindPivotOnBoard Is Nothing Then Exit Function
    For Each co In wsP.ChartObjects
        Set pt = PivotOfChart(co)
        If Not pt Is Nothing Then
            If pt.Name = nm Then
                Set FindPivotOnBoard = pt
                Exit Function
            End If
        End If
    Next co
End Function


Public Sub G_Detay()
    Dim wsP As Object, pt As Object
    On Error GoTo Fail
    Set wsP = ActiveBoard(Application.ActiveWorkbook)
    If wsP Is Nothing Then
        Say LX(TX("\u00D6nce panoya grafik ekle."))
        Exit Sub
    End If
    Set pt = ChoosePivot(wsP)
    If pt Is Nothing Then Exit Sub
    DrillInto pt
    Exit Sub
Fail:
    Oops
End Sub


' Dilimleyici: panodaki tum PivotTable'lara baglanir
Public Sub G_Dilimleyici()
    Dim s As String, c As Long, ans As String, k As Long, wb As Object, wsP As Object, wsH As Object, pt As Object, sc As Object, firstPt As Object, field As String, nSl As Long, i As Long, topY As Double
    If Not ProfileActive() Then Exit Sub
    For c = 1 To mPN
        If mPKind(c) = K_CAT Or mPKind(c) = K_DATE Then s = s & c & " = " & mPNames(c) & vbCrLf
    Next c
    If Not AskTextUI(LX(TX("Hangi s\u00FCtunlar i\u00E7in dilimleyici kurulsun? (\u00F6rnek: 2,3)")) & vbCrLf & vbCrLf & s, "", ans) Then Exit Sub
    Set wb = mPWs.Parent
    Set wsP = FindInBook(wb.Worksheets(1), "Panom")
    Set wsH = FindInBook(wb.Worksheets(1), "Panom_Hesap")
    If wsP Is Nothing Or wsH Is Nothing Then
        Say LX(TX("\u00D6nce Panom sayfas\u0131na bir grafik ekle."))
        Exit Sub
    End If
    On Error Resume Next
    Set firstPt = wsH.PivotTables(1)
    On Error GoTo 0
    If firstPt Is Nothing Then
        Say LX(TX("Panoda PivotTable grafi\u011Fi yok."))
        Exit Sub
    End If
    On Error GoTo Fail
    nSl = wb.SlicerCaches.Count
    topY = 84 + nSl * 176
    Dim p As Variant
    p = Split(Replace(ans, " ", ""), ",")
    For i = 0 To UBound(p)
        If IsDigitsOnly(CStr(p(i))) Then
            k = CLng(p(i))
            If k >= 1 And k <= mPN Then
                field = mPNames(k)
                Set sc = Nothing
                On Error Resume Next
                Set sc = wb.SlicerCaches.Add2(firstPt, field)
                If sc Is Nothing Then Set sc = wb.SlicerCaches.Add(firstPt, field)
                On Error GoTo Fail
                If Not sc Is Nothing Then
                    For Each pt In AllPivots(wsP, wsH)
                        If pt.Name <> firstPt.Name Then
                            On Error Resume Next
                            sc.PivotTables.AddPivotTable pt
                            On Error GoTo Fail
                        End If
                    Next pt
                    sc.Slicers.Add wsP, , "sl" & (wb.SlicerCaches.Count), field, topY, 6, 172, 170
                    topY = topY + 176
                End If
            End If
        End If
    Next i
    wsP.Activate
    Exit Sub
Fail:
    Oops
End Sub


Private Function AllPivots(ByVal wsP As Object, ByVal wsH As Object) As Collection
    Dim out As New Collection, pt As Object
    On Error Resume Next
    For Each pt In wsH.PivotTables
        out.Add pt
    Next pt
    For Each pt In wsP.PivotTables
        out.Add pt
    Next pt
    On Error GoTo 0
    Set AllPivots = out
End Function


Public Sub G_Kpi()
    Dim wb As Object, wsP As Object, wsH As Object, pc As Object, s As String, c As Long, ans As String, p As Variant, i As Long, k As Long, pt As Object, sp As GSpec, cap2 As String, col As Long, dest As Long
    If Not ProfileActive() Then Exit Sub
    For c = 1 To mPN
        If mPKind(c) = K_NUM Then s = s & c & " = " & mPNames(c) & vbCrLf
    Next c
    If Len(s) = 0 Then
        Say LX(TX("Tabloda say\u0131 s\u00FCtunu yok."))
        Exit Sub
    End If
    If Not AskTextUI(LX(TX("KPI kart\u0131 i\u00E7in s\u00FCtun numaralar\u0131 (\u00F6rnek: 3,4)")) & vbCrLf & vbCrLf & s, "", ans) Then Exit Sub
    On Error GoTo Fail
    Set wb = mPWs.Parent
    Set wsP = BoardSheet(wb)
    Set wsH = CalcSheet(wb)
    Set pc = CacheFor(wb, wsH)
    p = Split(Replace(ans, " ", ""), ",")
    dest = 4
    For i = 0 To UBound(p)
        If IsDigitsOnly(CStr(p(i))) Then
            k = CLng(p(i))
            If k >= 1 And k <= mPN Then
                sp.Y = mPNames(k)
                sp.Agg = IIf(mPSum(k), "sum", "mean")
                cap2 = ValueCaption(sp)
                col = NextPivotCol(wsH)
                Set pt = pc.CreatePivotTable(TableDestination:=wsH.Cells(3, col), TableName:="ptK" & (wsH.PivotTables.Count + 1))
                AddMeasureField pt, sp, cap2
                Do While Len(CStr(wsP.Cells(2, dest).Formula)) > 0
                    dest = dest + 4
                Loop
                PlaceKpiRow wsP, wsH, pt, dest, cap2
                AttachSlicers wb, pt
                dest = dest + 4
            End If
        End If
    Next i
    wsP.Activate
    Exit Sub
Fail:
    Oops
End Sub


Private Sub PlaceKpiRow(ByVal wsP As Object, ByVal wsH As Object, ByVal pt As Object, ByVal col As Long, ByVal cap2 As String)
    Dim src As Object
    Set src = pt.DataBodyRange.Cells(1, 1)
    wsP.Cells(2, col).Value = "'" & cap2
    wsP.Cells(2, col).Font.Size = 10
    wsP.Cells(3, col).Formula = "='" & wsH.Name & "'!" & src.Address
    wsP.Cells(3, col).NumberFormat = "#,##0"
    wsP.Cells(3, col).Font.Bold = True
    wsP.Cells(3, col).Font.Size = 20
    wsP.Cells(3, col).HorizontalAlignment = -4131
End Sub


Public Sub G_Yenile()
    Dim wb As Object, wsP As Object, sh As Object, pt As Object, wsH As Object, home As Object, note As String
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Set home = Application.ActiveSheet
    Set wsP = FindInBook(wb.Worksheets(1), "Panom")
    Set wsH = FindInBook(wb.Worksheets(1), "Panom_Hesap")
    If Not wsP Is Nothing And Not wsH Is Nothing Then note = ExtendPanoSource(wb, wsP, wsH)
    wb.RefreshAll
    If wsP Is Nothing Then Exit Sub
    ' Bilgi isaretleri yeniden hesaplanir
    On Error Resume Next
    For Each pt In wsH.PivotTables
        Set sh = Nothing
        Set sh = wsP.Shapes("ipucu_" & pt.Name)
        If Not sh Is Nothing Then sh.Hyperlink.ScreenTip = Left$(PivotSummary(pt, sh.AlternativeText), 250)
    Next pt
    home.Activate
    On Error GoTo 0
    If Len(note) > 0 Then Say note
    Exit Sub
Fail:
    Oops
End Sub


' Tabloya eklenen satirlari panoya alir: yardimci sutunlar uzar, pivot kaynagi guncellenir, ham grafikler yeniden cizilir
Private Function ExtendPanoSource(ByVal wb As Object, ByVal wsP As Object, ByVal wsH As Object) As String
    Dim wsS As Object, oldLast As Long, c As Long, rng As Object, pt As Object, done As Boolean, r As Long, m As Object, key As String, sp As GSpec, co As Object, x As Double, y As Double, w As Double, h As Double, ay As Object, ar As Long, oldName As String
    If Len(CStr(wsH.Range("A1").Value)) = 0 Then Exit Function
    Set wsS = FindInBook(wsP, CStr(wsH.Range("A1").Value))
    If wsS Is Nothing Then Exit Function
    wsS.Activate
    wsS.Range(CStr(wsH.Range("A2").Value)).Select
    If Not ProfileActive() Then Exit Function
    oldLast = mPLast
    c = mPCol1
    Do While Len(CStr(mPWs.Cells(mPHdr, c).Formula)) > 0
        If Left$(CStr(mPWs.Cells(mPHdr, c).Value), 1) = "_" Then
            Set rng = mPWs.Range(mPWs.Cells(mPFirst, c), mPWs.Cells(mPLast, c))
            If rng.Cells.Count > 1 Then rng.FillDown
        End If
        c = c + 1
    Loop
    On Error Resume Next
    For Each pt In wsH.PivotTables
        If Not done Then
            pt.PivotCache.SourceData = SourceAddress()
            If Err.Number = 0 Then done = True
            Err.Clear
        End If
    Next pt
    If Not done Then
        For Each pt In wsP.PivotTables
            If Not done Then
                pt.PivotCache.SourceData = SourceAddress()
                If Err.Number = 0 Then done = True
                Err.Clear
            End If
        Next pt
    End If
    On Error GoTo 0
    ' Dagilim, histogram ve harita
    Set m = MapSheet(wb)
    Set ay = FindInBook(wb.Worksheets(1), "Panom_Ayar")
    r = 1
    Do While Len(CStr(m.Cells(r, 1).Value)) > 0
        key = CStr(m.Cells(r, 1).Value)
        If Left$(key, 8) = "scatter" & vbTab Or Left$(key, 5) = "hist" & vbTab Or Left$(key, 3) = "k2" & vbTab Then
            If SpecFromKey(key, sp) Then
                Set co = Nothing
                On Error Resume Next
                If sp.Kind <> "k2" Then
                    Set co = wsP.ChartObjects(CStr(m.Cells(r, 2).Value))
                ElseIf Not K2IsPivot(sp.K) Then
                    Set co = wsP.ChartObjects(CStr(m.Cells(r, 2).Value))
                End If
                On Error GoTo 0
                If Not co Is Nothing Then
                    x = co.Left
                    y = co.Top
                    w = co.Width
                    h = co.Height
                    oldName = co.Name
                    co.Delete
                    If sp.Kind = "k2" Then
                        K2Place wsP, wsH, sp, x, y, w, h
                    Else
                        BuildRawChart wsP, wsH, sp, x, y, w, h
                    End If
                    m.Cells(r, 2).Value = "'" & wsP.ChartObjects(wsP.ChartObjects.Count).Name
                    If Not ay Is Nothing Then
                        ar = AyarRowOf(ay, oldName)
                        If ar > 0 Then ay.Cells(ar, 8).Value = "'" & wsP.ChartObjects(wsP.ChartObjects.Count).Name
                    End If
                End If
            End If
        End If
        r = r + 1
    Loop
    If Not done And wsH.PivotTables.Count + wsP.PivotTables.Count > 0 Then ExtendPanoSource = LX(TX("Pivot kayna\u011F\u0131 otomatik g\u00FCncellenemedi. Yeni sat\u0131rlar i\u00E7in grafikleri yeniden ekle."))
End Function


' ---------- Turkiye haritasi ----------

Private Function IlNames() As String
    IlNames = "|adana|adiyaman|afyonkarahisar|agri|aksaray|amasya|ankara|antalya|ardahan|artvin|aydin|balikesir|bartin|batman|bayburt|bilecik|bingol|bitlis|bolu|burdur|bursa|canakkale|cankiri|corum|denizli|diyarbakir|duzce|edirne|elazig|erzincan|erzurum|eskisehir|gaziantep|giresun|gumushane|hakkari|hatay|igdir|isparta|istanbul|izmir|kahramanmaras|karabuk|karaman|kars|kastamonu|kayseri|kilis|kirikkale|kirklareli|kirsehir|kocaeli|konya|kutahya|malatya|manisa|mardin|mersin|mugla|mus|nevsehir|nigde|ordu|osmaniye|rize|sakarya|samsun|sanliurfa|siirt|sinop|sirnak|sivas|tekirdag|tokat|trabzon|tunceli|usak|van|yalova|yozgat|zonguldak|"
End Function


Public Function GeoShare(ByVal joined As String) As Double
    Dim p As Variant, i As Long, n As Long, hit As Long, list As String, f As String
    list = IlNames()
    p = Split(joined, vbLf)
    For i = 0 To UBound(p)
        If Len(p(i)) > 0 Then
            n = n + 1
            f = FoldTr(CStr(p(i)))
            If InStr(list, "|" & f & "|") > 0 Then hit = hit + 1
        End If
    Next i
    If n >= 2 And hit >= 2 Then GeoShare = hit / n
End Function


Private Function GeoIs(ByVal c As Long) As Boolean
    If c < 1 Then Exit Function
    If mPKind(c) <> K_CAT Then Exit Function
    GeoIs = GeoShare(mPVals(c)) >= 0.6
End Function


Private Function GeoColumnFor(ByVal d1 As Long) As Long
    Dim c As Long
    If GeoIs(d1) Then
        GeoColumnFor = d1
        Exit Function
    End If
    For c = 1 To mPN
        If GeoIs(c) Then
            GeoColumnFor = c
            Exit Function
        End If
    Next c
End Function


Public Sub G_GrafikListesi()
    Dim wsP As Object, co As Object, s As String, i As Long, ans As String, p As Variant, k As Long, sh As Object
    Set wsP = ActiveBoard(Application.ActiveWorkbook)
    If wsP Is Nothing Then
        Say LX(TX("Panom sayfas\u0131 yok."))
        Exit Sub
    End If
    If wsP.ChartObjects.Count = 0 Then
        Say LX("Panoda grafik yok.")
        Exit Sub
    End If
    For i = 1 To wsP.ChartObjects.Count
        Set co = wsP.ChartObjects(i)
        s = s & i & IIf(co.Visible, LX(TX(" [a\u00E7\u0131k] ")), LX(" [gizli] ")) & Left$(ChartTitleOf(co), 46) & vbCrLf
    Next i
    If Not AskTextUI(LX(TX("Gizlemek veya geri a\u00E7mak istediklerinin numaras\u0131n\u0131 yaz (\u00F6rnek: 2,4). Kal\u0131c\u0131 silmek i\u00E7in grafi\u011Fi se\u00E7ip Delete'e bas.")) & vbCrLf & vbCrLf & s, "", ans) Then Exit Sub
    p = Split(Replace(ans, " ", ""), ",")
    On Error Resume Next
    For i = 0 To UBound(p)
        If IsDigitsOnly(CStr(p(i))) Then
            k = CLng(p(i))
            If k >= 1 And k <= wsP.ChartObjects.Count Then wsP.ChartObjects(k).Visible = Not wsP.ChartObjects(k).Visible
        End If
    Next i
    On Error GoTo 0
End Sub


Private Function ChartTitleOf(ByVal co As Object) As String
    On Error Resume Next
    ChartTitleOf = co.Chart.ChartTitle.Text
    If Len(ChartTitleOf) = 0 Then ChartTitleOf = co.Name
    On Error GoTo 0
End Function


' ---------- Yer imleri: dilimleyici secimi ve gorunen grafikler ----------

Public Sub G_YerImiKaydet()
    Dim wb As Object, ws As Object, nm As String, r As Long, sc As Object, it As Object, co As Object, wsP As Object, sel As String
    Set wb = Application.ActiveWorkbook
    Set wsP = ActiveBoard(wb)
    If wsP Is Nothing Then
        Say LX(TX("\u00D6nce Panom sayfas\u0131na grafik ekle."))
        Exit Sub
    End If
    If Not AskTextUI(LX(TX("Bu g\u00F6r\u00FCn\u00FCm\u00FCn ad\u0131?")), LX(TX("G\u00F6r\u00FCn\u00FCm 1")), nm) Then Exit Sub
    On Error GoTo Fail
    Set ws = BookmarkSheet(wb)
    DeleteBookmarkRows ws, nm
    r = BookmarkLast(ws) + 1
    On Error Resume Next
    For Each sc In wb.SlicerCaches
        sel = ""
        For Each it In sc.SlicerItems
            If it.Selected Then sel = sel & it.Name & vbLf
        Next it
        ws.Cells(r, 1).Value = "'" & nm
        ws.Cells(r, 2).Value = "D"
        ws.Cells(r, 3).Value = "'" & sc.Name
        ws.Cells(r, 4).Value = "'" & sel
        r = r + 1
    Next sc
    For Each co In wsP.ChartObjects
        If ChartInBookmark(wb, co.Name) Then
            ws.Cells(r, 1).Value = "'" & nm
            ws.Cells(r, 2).Value = "G"
            ws.Cells(r, 3).Value = "'" & co.Name
            ws.Cells(r, 4).Value = IIf(co.Visible, "1", "0")
            ws.Cells(r, 5).Value = "'" & wsP.Name
            r = r + 1
        End If
    Next co
    On Error GoTo 0
    RefreshBmButtons wsP
    Say nm & LX(" kaydedildi.")
    Exit Sub
Fail:
    Oops
End Sub


Private Function ActiveBoard(ByVal wb As Object) As Object
    Dim a As Object
    Set a = Application.ActiveSheet
    If a.ChartObjects.Count > 0 Then
        Set ActiveBoard = a
    Else
        Set ActiveBoard = FindInBook(a, "Panom")
    End If
End Function


Private Function BookmarkSheet(ByVal wb As Object) As Object
    Dim ws As Object
    Set ws = FindInBook(wb.Worksheets(1), "Panom_YerImi")
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = "Panom_YerImi"
        ws.Visible = 0
    End If
    Set BookmarkSheet = ws
End Function


Private Function BookmarkLast(ByVal ws As Object) As Long
    Dim r As Long
    r = 0
    Do While Len(CStr(ws.Cells(r + 1, 1).Value)) > 0
        r = r + 1
    Loop
    BookmarkLast = r
End Function


Private Sub DeleteBookmarkRows(ByVal ws As Object, ByVal nm As String)
    Dim r As Long
    For r = BookmarkLast(ws) To 1 Step -1
        If CStr(ws.Cells(r, 1).Value) = nm Then ws.Rows(r).Delete
    Next r
End Sub


Private Function BookmarkNames(ByVal ws As Object) As String
    Dim r As Long, s As String
    For r = 1 To BookmarkLast(ws)
        If InStr(vbLf & s, vbLf & CStr(ws.Cells(r, 1).Value) & vbLf) = 0 Then s = s & CStr(ws.Cells(r, 1).Value) & vbLf
    Next r
    BookmarkNames = s
End Function


Public Sub G_YerImiAc()
    Dim wb As Object, ws As Object, names As Variant, s As String, i As Long, ans As String, nm As String, k As Long
    Set wb = Application.ActiveWorkbook
    Set ws = FindInBook(wb.Worksheets(1), "Panom_YerImi")
    If ws Is Nothing Then
        Say LX(TX("Kay\u0131tl\u0131 g\u00F6r\u00FCn\u00FCm yok."))
        Exit Sub
    End If
    names = Split(BookmarkNames(ws), vbLf)
    For i = 0 To UBound(names)
        If Len(names(i)) > 0 Then s = s & (i + 1) & " = " & names(i) & vbCrLf
    Next i
    If Len(s) = 0 Then
        Say LX(TX("Kay\u0131tl\u0131 g\u00F6r\u00FCn\u00FCm yok."))
        Exit Sub
    End If
    If Not AskTextUI(LX(TX("Hangi g\u00F6r\u00FCn\u00FCm a\u00E7\u0131ls\u0131n?")) & vbCrLf & vbCrLf & s, "1", ans) Then Exit Sub
    If Not IsDigitsOnly(ans) Then Exit Sub
    k = CLng(ans) - 1
    If k < 0 Or k > UBound(names) Then Exit Sub
    nm = CStr(names(k))
    ApplyBookmark wb, nm
End Sub


Private Sub ApplyBookmark(ByVal wb As Object, ByVal nm As String)
    Dim ws As Object, r As Long, sc As Object, it As Object, keep As String, wsP As Object
    Set ws = FindInBook(wb.Worksheets(1), "Panom_YerImi")
    If ws Is Nothing Then Exit Sub
    On Error Resume Next
    Application.ScreenUpdating = False
    For r = 1 To BookmarkLast(ws)
        If CStr(ws.Cells(r, 1).Value) = nm Then
            If CStr(ws.Cells(r, 2).Value) = "D" Then
                Set sc = wb.SlicerCaches(CStr(ws.Cells(r, 3).Value))
                keep = vbLf & CStr(ws.Cells(r, 4).Value)
                sc.ClearManualFilter
                For Each it In sc.SlicerItems
                    If InStr(keep, vbLf & it.Name & vbLf) = 0 Then it.Selected = False
                Next it
            Else
                Set wsP = FindInBook(ws, CStr(ws.Cells(r, 5).Value))
                wsP.ChartObjects(CStr(ws.Cells(r, 3).Value)).Visible = (CStr(ws.Cells(r, 4).Value) = "1")
            End If
        End If
    Next r
    Application.ScreenUpdating = True
    If Not wsP Is Nothing Then wsP.Activate
    On Error GoTo 0
End Sub


' ---------- Tablolar arasi iliski ----------

Public Function NormKey(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    NormKey = LowerTrText(CleanInvisible(CStr(v)))
End Function


' Iki sutunun degerleri ne kadar ortusuyor: anahtar tablosunun kaci listede var, liste tekil mi
Public Sub OverlapStats(ByRef keys As Variant, ByRef list As Variant, ByRef matchPct As Double, ByRef listUnique As Boolean, ByRef nKeys As Long)
    Dim seen As Object, dup As Boolean, r As Long, s As String, isNum As Boolean, hit As Long, n As Long
    Set seen = NewSet()
    For r = 1 To UBound(list, 1)
        s = NormKey(list(r, 1))
        If Len(s) > 0 Then
            If IndexGet(seen, s) > 0 Then
                dup = True
            Else
                IndexPut seen, s, 1
            End If
        End If
    Next r
    For r = 1 To UBound(keys, 1)
        s = NormKey(keys(r, 1))
        If Len(s) > 0 Then
            n = n + 1
            If IndexGet(seen, s) > 0 Then hit = hit + 1
        End If
    Next r
    nKeys = n
    If n > 0 Then matchPct = hit / n Else matchPct = 0
    listUnique = Not dup
End Sub


Public Sub G_Iliski()
    Dim wb As Object, home As Object, w As Object, c As Long, oc As Long, region As Object, hdr As String, best As Double, keys As Variant, list As Variant, pct As Double, uq As Boolean, nK As Long, lines As String, n As Long
    Dim rank(1 To 40) As Double, tag(1 To 40) As String, fromCol(1 To 40) As Long, toWs(1 To 40) As Object, toCol(1 To 40) As Long, ans As String, k As Long, s As String, cands As Long, lr As Long, hdrRow As Long, firstRow As Long, sameName As Boolean, retCell As Object, names As String, more As Boolean, pctTxt As String
    If Not ProfileActive() Then Exit Sub
    On Error GoTo Fail
    Set home = mPWs
    Set wb = home.Parent
    For Each w In wb.Worksheets
        If w.Name <> home.Name And w.Visible = -1 And Left$(w.Name, 5) <> "Panom" And Right$(w.Name, 6) <> " hesap" And InStr("|Denetim|Veri_Profili|Karsilastirma|Uzun|Benzersiz|", "|" & w.Name & "|") = 0 Then
            If Application.WorksheetFunction.CountA(w.UsedRange) > 1 Then
                Set region = w.UsedRange
                hdrRow = region.Row
                firstRow = hdrRow + 1
                lr = hdrRow + region.Rows.Count - 1
                If lr >= firstRow Then
                    For oc = region.Column To region.Column + region.Columns.Count - 1
                        hdr = CStr(w.Cells(hdrRow, oc).Text)
                        If Len(hdr) > 0 And Left$(hdr, 1) <> "_" Then
                            For c = 1 To mPN
                                sameName = (FoldTr(hdr) = FoldTr(mPNames(c)))
                                If (sameName Or mPKind(c) = K_ID Or mPKind(c) = K_CAT) And n < 40 Then
                                    keys = ColumnArray(home.Range(home.Cells(mPFirst, mPCol1 + c - 1), home.Cells(mPLast, mPCol1 + c - 1)))
                                    list = ColumnArray(w.Range(w.Cells(firstRow, oc), w.Cells(lr, oc)))
                                    OverlapStats keys, list, pct, uq, nK
                                    If nK > 0 And ((sameName And pct > 0.3) Or (uq And pct > 0.7)) Then
                                        n = n + 1
                                        fromCol(n) = mPCol1 + c - 1
                                        Set toWs(n) = w
                                        toCol(n) = oc
                                        pctTxt = "%" & Round(pct * 100, 0)
                                        rank(n) = pct + IIf(uq, 10, 0) + IIf(sameName, 1, 0)
                                        tag(n) = Left$(mPNames(c), 16) & " -> " & Left$(w.Name, 14) & "." & Left$(hdr, 14) & " (" & pctTxt & IIf(uq, LX(", tekil"), LX(TX(", tekrarl\u0131"))) & ")"
                                    End If
                                End If
                            Next c
                        End If
                    Next oc
                End If
            End If
        End If
    Next w
    If n = 0 Then
        Say LX(TX("Bu tabloyla di\u011Fer sayfalar aras\u0131nda ili\u015Fki bulunamad\u0131. Listeler ayn\u0131 dosyada ayr\u0131 sayfalarda olmal\u0131."))
        Exit Sub
    End If
    ' Once en guvenilir iliskiler: liste tekil, adlar ayni, ortusme yuksek
    Dim a1 As Long, a2 As Long, tmpD As Double, tmpS As String, tmpL As Long, tmpO As Object
    For a1 = 1 To n - 1
        For a2 = a1 + 1 To n
            If rank(a2) > rank(a1) Then
                tmpD = rank(a1): rank(a1) = rank(a2): rank(a2) = tmpD
                tmpS = tag(a1): tag(a1) = tag(a2): tag(a2) = tmpS
                tmpL = fromCol(a1): fromCol(a1) = fromCol(a2): fromCol(a2) = tmpL
                tmpL = toCol(a1): toCol(a1) = toCol(a2): toCol(a2) = tmpL
                Set tmpO = toWs(a1): Set toWs(a1) = toWs(a2): Set toWs(a2) = tmpO
            End If
        Next a2
    Next a1
    For a1 = 1 To n
        If a1 <= 15 Then lines = lines & a1 & " = " & tag(a1) & vbCrLf
    Next a1
    If Not AskTextUI(LX(TX("Bulunan ili\u015Fkiler. Y\u00FCzde, bu tablodaki de\u011Ferlerin ka\u00E7\u0131n\u0131n listede bulundu\u011Fudur.")) & vbCrLf & vbCrLf & lines & vbCrLf & LX(TX("Kullan\u0131lacak numara:")), "1", ans) Then Exit Sub
    If Not IsDigitsOnly(ans) Then Exit Sub
    k = CLng(ans)
    If k < 1 Or k > n Then Exit Sub
    Set w = toWs(k)
    keys = ColumnArray(home.Range(home.Cells(mPFirst, fromCol(k)), home.Cells(mPLast, fromCol(k))))
    Set region = w.UsedRange
    list = ColumnArray(w.Range(w.Cells(region.Row + 1, toCol(k)), w.Cells(region.Row + region.Rows.Count - 1, toCol(k))))
    OverlapStats keys, list, pct, uq, nK
    If Not uq Then
        If Not AskYesUI(LX(TX("Dikkat: Listede ayn\u0131 de\u011Fer birden \u00E7ok kez ge\u00E7iyor. \u0130lk e\u015Fle\u015Fen sat\u0131r getirilir, sonu\u00E7lar yan\u0131lt\u0131c\u0131 olabilir. Devam edilsin mi?"))) Then Exit Sub
    End If
    ' Getirilecek sutunlar
    s = ""
    For oc = region.Column To region.Column + region.Columns.Count - 1
        If oc <> toCol(k) Then s = s & oc & " = " & CStr(w.Cells(region.Row, oc).Text) & vbCrLf
    Next oc
    If Not AskTextUI(LX(TX("Bu tabloya hangi s\u00FCtunlar gelsin? (\u00F6rnek: 2,3)")) & vbCrLf & vbCrLf & s, "", names) Then Exit Sub
    Dim errs As Long, missed As Long, p As Variant, i As Long, t As TableCtx, target As Object, f As String, whole As Boolean, kc As Long, rr1 As Long, rr2 As Long, cellK As Object, added As Long, keep As String
    p = Split(Replace(names, " ", ""), ",")
    home.Activate
    home.Cells(mPFirst, fromCol(k)).Select
    Set cellK = w.Cells(region.Row, toCol(k))
    keep = mOutMode
    mOutMode = "right"
    For i = 0 To UBound(p)
        If IsDigitsOnly(CStr(p(i))) Then
            kc = CLng(p(i))
            If kc >= region.Column And kc < region.Column + region.Columns.Count And kc <> toCol(k) Then
                If GetTable(t) Then
                    whole = ColumnIsClean(cellK)
                    DataRows cellK, rr1, rr2
                    f = FIndexMatch(RowRef(t, fromCol(k)), SpanRef(w, toCol(k), toCol(k), whole, rr1, rr2, t.outWs), SpanRef(w, kc, kc, whole, rr1, rr2, t.outWs), "")
                    errs = NewColumn(t, CStr(w.Cells(region.Row, kc).Text), f, "", target)
                    If errs > missed Then missed = errs
                    added = added + 1
                    home.Cells(mPFirst, fromCol(k)).Select
                End If
            End If
        End If
    Next i
    mOutMode = keep
    If missed > 0 Then
        Say added & LX(TX(" s\u00FCtun getirildi. ")) & missed & LX(TX(" sat\u0131r e\u015Fle\u015Fmedi. Nedenini g\u00F6rmek i\u00E7in anahtar s\u00FCtunda D\u00DC\u015EEYARA ile e\u015Fle\u015Fme kontrol\u00FCn\u00FC kullan."))
    Else
        Say added & LX(TX(" s\u00FCtun getirildi, b\u00FCt\u00FCn sat\u0131rlar e\u015Fle\u015Fti."))
    End If
    Exit Sub
Fail:
    Oops
End Sub


' ---------- Deger donusumleri (Excel'e dokunmaz) ----------

Private Function IsEmailChar(ByVal ch As String) As Boolean
    Dim c As String
    c = LCase$(ch)
    IsEmailChar = (c >= "a" And c <= "z") Or (c >= "0" And c <= "9") Or InStr("._-+", c) > 0
End Function


Public Function ExtractEmail(ByVal s As String) As String
    Dim p As Long, a As Long, b As Long
    p = InStr(s, "@")
    Do While p > 0
        a = p - 1
        Do While a >= 1
            If Not IsEmailChar(Mid$(s, a, 1)) Then Exit Do
            a = a - 1
        Loop
        b = p + 1
        Do While b <= Len(s)
            If Not IsEmailChar(Mid$(s, b, 1)) Then Exit Do
            b = b + 1
        Loop
        Dim cand As String
        cand = Mid$(s, a + 1, b - a - 1)
        Do While Right$(cand, 1) = "."
            cand = Left$(cand, Len(cand) - 1)
        Loop
        If p - a > 1 And InStr(Mid$(cand, InStr(cand, "@")), ".") > 0 Then
            ExtractEmail = cand
            Exit Function
        End If
        p = InStr(p + 1, s, "@")
    Loop
End Function


Public Function ExtractUrl(ByVal s As String) As String
    Dim p As Long, f As String, i As Long, e As Long, cand As String
    f = LCase$(s)
    p = InStr(f, "http://")
    If p = 0 Then p = InStr(f, "https://")
    If p = 0 Then p = InStr(f, "www.")
    If p = 0 Then Exit Function
    e = p
    Do While e <= Len(s)
        If InStr(" " & vbTab & "<>""", Mid$(s, e, 1)) > 0 Then Exit Do
        e = e + 1
    Loop
    cand = Mid$(s, p, e - p)
    Do While Len(cand) > 0 And InStr(".,;:)", Right$(cand, 1)) > 0
        cand = Left$(cand, Len(cand) - 1)
    Loop
    ExtractUrl = cand
End Function


' Turkiye biciminde telefon: 05xx, +90 5xx; rakamlari sadelestirir
Public Function ExtractPhone(ByVal s As String) As String
    Dim i As Long, ch As String, run As String, best As String, d As String
    For i = 1 To Len(s) + 1
        If i <= Len(s) Then ch = Mid$(s, i, 1) Else ch = "x"
        If InStr("0123456789 ()-+./", ch) > 0 Then
            run = run & ch
        Else
            d = DigitsIn(run)
            If Len(d) >= 10 And Len(d) <= 13 Then
                If Len(d) > Len(best) Then best = d
            End If
            run = ""
        End If
    Next i
    If Len(best) = 0 Then Exit Function
    If Left$(best, 2) = "90" And Len(best) = 12 Then best = Mid$(best, 3)
    If Left$(best, 1) = "0" And Len(best) = 11 Then best = Mid$(best, 2)
    ExtractPhone = best
End Function


Public Function ExtractNumber(ByVal s As String) As String
    Dim i As Long, ch As String, run As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If ch >= "0" And ch <= "9" Then
            run = run & ch
        ElseIf (ch = "," Or ch = ".") And Len(run) > 0 Then
            If i < Len(s) Then
                If Mid$(s, i + 1, 1) >= "0" And Mid$(s, i + 1, 1) <= "9" Then run = run & ch Else Exit For
            Else
                Exit For
            End If
        ElseIf ch = "-" And Len(run) = 0 Then
            If i < Len(s) Then
                If Mid$(s, i + 1, 1) >= "0" And Mid$(s, i + 1, 1) <= "9" Then run = "-"
            End If
        ElseIf Len(run) > 0 Then
            Exit For
        End If
    Next i
    ExtractNumber = run
End Function


Public Function BetweenMarks(ByVal s As String, ByVal a As String, ByVal b As String) As String
    Dim p As Long, q As Long
    p = InStr(s, a)
    If p = 0 Then Exit Function
    p = p + Len(a)
    q = InStr(p, s, b)
    If q = 0 Then Exit Function
    BetweenMarks = Mid$(s, p, q - p)
End Function


Public Function MaskText(ByVal s As String) As String
    Dim n As Long, p As Long
    n = Len(s)
    p = InStr(s, "@")
    If p > 2 Then
        MaskText = Left$(s, 1) & String$(p - 2, "*") & Mid$(s, p)
    ElseIf n <= 2 Then
        MaskText = String$(n, "*")
    ElseIf n <= 5 Then
        MaskText = Left$(s, 1) & String$(n - 1, "*")
    Else
        MaskText = Left$(s, 2) & String$(n - 4, "*") & Right$(s, 2)
    End If
End Function


' Bozuk kodlanmis Turkce harfler:  -> i gibi
Public Function FixMojibake(ByVal s As String) As String
    Dim r As String
    r = FixMojibakePairs(s)
    ' cp1254 harfleri cp1252 ile okunduysa
    r = Replace(r, ChrW$(240), ChrW$(287))
    r = Replace(r, ChrW$(208), ChrW$(286))
    r = Replace(r, ChrW$(253), ChrW$(305))
    r = Replace(r, ChrW$(221), ChrW$(304))
    r = Replace(r, ChrW$(254), ChrW$(351))
    r = Replace(r, ChrW$(222), ChrW$(350))
    FixMojibake = r
End Function


' Yalniz iki baytlik kaliplar (UTF-8 baytlari cp1252/latin1 diye okunmus); tarayicidaki fixMojibakePairs ile ayni tablo.
' Tek harflik cp1254 kaliplari (, ) baska dillerde gercek harf olabilecegi icin okurken kendiliginden uygulanmaz.
Public Function FixMojibakePairs(ByVal s As String) As String
    Dim r As String, pairs As Variant, i As Long
    r = s
    If InStr(r, ChrW$(196)) = 0 And InStr(r, ChrW$(197)) = 0 And InStr(r, ChrW$(195)) = 0 Then
        FixMojibakePairs = r
        Exit Function
    End If
    ' Ikinci bayt hem cp1252 hem latin1 olarak okunmus olabilir
    pairs = Array(Array(196, 177, 305), Array(196, 176, 304), Array(197, 376, 351), Array(197, 159, 351), Array(197, 382, 350), Array(197, 158, 350), Array(196, 376, 287), Array(196, 159, 287), Array(196, 382, 286), Array(196, 158, 286), Array(195, 188, 252), Array(195, 339, 220), Array(195, 156, 220), Array(195, 182, 246), Array(195, 8211, 214), Array(195, 150, 214), Array(195, 167, 231), Array(195, 8225, 199), Array(195, 135, 199))
    For i = 0 To UBound(pairs)
        r = Replace(r, ChrW$(pairs(i)(0)) & ChrW$(pairs(i)(1)), ChrW$(pairs(i)(2)))
    Next i
    FixMojibakePairs = r
End Function


Public Function PadZero(ByVal v As Variant, ByVal n As Long) As String
    Dim s As String
    s = CStr(v)
    If Len(s) >= n Then
        PadZero = s
    Else
        PadZero = String$(n - Len(s), "0") & s
    End If
End Function


Private Function ThreeDigitsTr(ByVal n As Long) As String
    Dim ones As Variant, tens As Variant, s As String
    ones = Array("", "bir", "iki", TX("\u00FC\u00E7"), TX("d\u00F6rt"), TX("be\u015F"), TX("alt\u0131"), "yedi", "sekiz", "dokuz")
    tens = Array("", "on", "yirmi", "otuz", TX("k\u0131rk"), "elli", TX("altm\u0131\u015F"), TX("yetmi\u015F"), "seksen", "doksan")
    If n >= 100 Then
        If n \ 100 > 1 Then s = ones(n \ 100) & " "
        s = s & TX("y\u00FCz ")
    End If
    n = n Mod 100
    If n >= 10 Then s = s & tens(n \ 10) & " "
    If n Mod 10 > 0 Then s = s & ones(n Mod 10) & " "
    ThreeDigitsTr = s
End Function


Public Function NumberToWordsTr(ByVal x As Double) As String
    Dim whole As Double, frac As Long, s As String, scales As Variant, i As Long, group As Long, neg As Boolean, parts(0 To 4) As Long, nP As Long
    neg = x < 0
    x = Abs(x)
    whole = Int(x)
    frac = CLng((x - whole) * 100 + 0.0000001)
    If whole = 0 Then s = LX(TX("s\u0131f\u0131r "))
    scales = Array("", "bin ", "milyon ", "milyar ", "trilyon ")
    Do While whole >= 1 And nP <= 4
        parts(nP) = CLng(whole - Int(whole / 1000) * 1000)
        whole = Int(whole / 1000)
        nP = nP + 1
    Loop
    For i = nP - 1 To 0 Step -1
        group = parts(i)
        If group > 0 Then
            If i = 1 And group = 1 Then
                s = s & scales(1)
            Else
                s = s & ThreeDigitsTr(group) & scales(i)
            End If
        End If
    Next i
    If frac > 0 Then s = s & LX(TX("virg\u00FCl ")) & ThreeDigitsTr(frac)
    If neg Then s = "eksi " & s
    NumberToWordsTr = Trim$(s)
End Function


Public Function ProperTrText(ByVal s As String) As String
    Dim i As Long, ch As String, up As Boolean, r As String
    up = True
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr(" -/.,", ch) > 0 Then
            r = r & ch
            up = True
        ElseIf up Then
            If ch = "i" Then
                r = r & ChrW$(304)
            ElseIf ch = ChrW$(305) Then
                r = r & "I"
            Else
                r = r & UCase$(ch)
            End If
            up = False
        Else
            If ch = "I" Then
                r = r & ChrW$(305)
            ElseIf ch = ChrW$(304) Then
                r = r & "i"
            Else
                r = r & LCase$(ch)
            End If
        End If
    Next i
    ProperTrText = r
End Function


Public Function UpperTrText(ByVal s As String) As String
    UpperTrText = UCase$(Replace(Replace(s, "i", ChrW$(304)), ChrW$(305), "I"))
End Function


Public Function LowerTrText(ByVal s As String) As String
    LowerTrText = LCase$(Replace(Replace(s, "I", ChrW$(305)), ChrW$(304), "i"))
End Function


' Aralik kurali: 90:A;70:B;0:C -> ic ice EGER
Public Function BandsFormula(ByVal ref As String, ByVal rule As String) As String
    Dim p As Variant, i As Long, kv As Variant, f As String, closers As String
    p = Split(rule, ";")
    For i = 0 To UBound(p)
        kv = Split(CStr(p(i)), ":")
        If UBound(kv) <> 1 Then Exit Function
        If Len(NumberLiteral(CStr(kv(0)))) = 0 Then Exit Function
        If i = UBound(p) Then
            f = f & "IF(" & ref & ">=" & NumberLiteral(CStr(kv(0))) & "," & Lit(CStr(kv(1))) & ","""")"
        Else
            f = f & "IF(" & ref & ">=" & NumberLiteral(CStr(kv(0))) & "," & Lit(CStr(kv(1))) & ","
            closers = closers & ")"
        End If
    Next i
    BandsFormula = "=" & f & closers
End Function


' ---------- Sutundan deger ureten araclar ----------

Private Sub ValueTool(ByVal fn As String, ByVal headerFmt As String, ByVal a1 As String, ByVal a2 As String)
    Dim t As TableCtx, col As Long, v As Variant, r As Long, top As Long, whole As Object, target As Object, h As String, cellH As Object, s As String, n As Long, one(1 To 1, 1 To 1) As Variant
    On Error GoTo Fail
    ' Excel 365: kendiliginden guncellenen REGEX formulu; eski Excel: deger olarak
    If UseModern("rgx") Then
        s = LamInlineFormula(fn)
        If Len(s) > 0 Then
            If fn = "number" Then
                ColumnFormula s, headerFmt, "#,##0.##"
            Else
                ColumnFormula s, headerFmt, ""
            End If
            Exit Sub
        End If
    End If
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    Set whole = t.ws.Range(t.ws.Cells(t.firstRow, col), t.ws.Cells(t.lastRow, col))
    If whole.Cells.Count = 1 Then
        one(1, 1) = whole.Value
        v = one
    Else
        v = whole.Value
    End If
    n = UBound(v, 1)
    For r = 1 To n
        If Not IsError(v(r, 1)) Then
            If Not IsEmpty(v(r, 1)) Then v(r, 1) = ApplyValueFn(fn, v(r, 1), a1, a2)
        End If
    Next r
    If t.hdrRow > 0 Then top = t.hdrRow Else top = t.firstRow
    SaveUndo t.outWs.Range(t.outWs.Cells(top, t.destCol), t.outWs.Cells(t.lastRow, t.destCol))
    h = Replace(headerFmt, "{h}", HeaderOf(t, col))
    If t.hdrRow > 0 Then
        Set cellH = t.outWs.Cells(t.hdrRow, t.destCol)
        cellH.Value = UniqueHeader(t, h)
        On Error Resume Next
        cellH.Font.Bold = t.ws.Cells(t.hdrRow, t.lastCol).Font.Bold
        On Error GoTo Fail
    End If
    Set target = t.outWs.Range(t.outWs.Cells(t.firstRow, t.destCol), t.outWs.Cells(t.lastRow, t.destCol))
    If fn = "pad" Then target.NumberFormat = "@"
    If fn = "dateFix" Then target.NumberFormat = "dd.mm.yyyy"
    target.Value = v
    On Error Resume Next
    t.outWs.Columns(t.destCol).AutoFit
    On Error GoTo 0
    Exit Sub
Fail:
    Oops
End Sub


Private Function ApplyValueFn(ByVal fn As String, ByVal v As Variant, ByVal a1 As String, ByVal a2 As String) As Variant
    Dim s As String, p As Variant
    s = CStr(v)
    Select Case fn
        Case "email": ApplyValueFn = ExtractEmail(s)
        Case "phone": ApplyValueFn = ExtractPhone(s)
        Case "url": ApplyValueFn = ExtractUrl(s)
        Case "number"
            s = ExtractNumber(s)
            If Len(s) > 0 Then
                p = ParseNum(s, IIf(InStr(s, ",") > 0, ",", "."))
                If IsEmpty(p) Then ApplyValueFn = s Else ApplyValueFn = p
            Else
                ApplyValueFn = ""
            End If
        Case "between": ApplyValueFn = BetweenMarks(s, a1, a2)
        Case "mask": ApplyValueFn = MaskText(s)
        Case "mojibake": ApplyValueFn = FixMojibake(s)
        Case "pad": ApplyValueFn = PadZero(v, CLng(a1))
        Case "words"
            If VarType(v) = vbDouble Or VarType(v) = vbCurrency Or VarType(v) = vbLong Or VarType(v) = vbInteger Then
                ApplyValueFn = NumberToWordsTr(CDbl(v)) & IIf(Len(a1) > 0, " " & a1, "")
            Else
                ApplyValueFn = ""
            End If
        Case "upperTr": ApplyValueFn = UpperTrText(s)
        Case "lowerTr": ApplyValueFn = LowerTrText(s)
        Case "properTr": ApplyValueFn = ProperTrText(s)
        Case "dateFix"
            If VarType(v) = vbDate Then
                ApplyValueFn = v
            Else
                ApplyValueFn = ParseDateText(s, "dmy")
                If IsEmpty(ApplyValueFn) Then ApplyValueFn = v
            End If
        Case Else
            ApplyValueFn = v
    End Select
End Function

Public Sub F_Eposta()
    BeginStep "F_Eposta"
    Do_F_Eposta
    EndStep
End Sub


Private Sub Do_F_Eposta()
    ValueTool "email", "{h} e-posta", "", ""
End Sub

Public Sub F_Telefon()
    BeginStep "F_Telefon"
    Do_F_Telefon
    EndStep
End Sub

Private Sub Do_F_Telefon()
    ValueTool "phone", "{h} telefon", "", ""
End Sub

Public Sub F_Link()
    BeginStep "F_Link"
    Do_F_Link
    EndStep
End Sub

Private Sub Do_F_Link()
    ValueTool "url", "{h} link", "", ""
End Sub

Public Sub F_SayiAyikla()
    BeginStep "F_SayiAyikla"
    Do_F_SayiAyikla
    EndStep
End Sub

Private Sub Do_F_SayiAyikla()
    ValueTool "number", TX("{h} say\u0131"), "", ""
End Sub

Public Sub F_Maske()
    BeginStep "F_Maske"
    Do_F_Maske
    EndStep
End Sub

Private Sub Do_F_Maske()
    ValueTool "mask", "{h} (maskeli)", "", ""
End Sub

Public Sub F_TurkceOnar()
    BeginStep "F_TurkceOnar"
    Do_F_TurkceOnar
    EndStep
End Sub

Private Sub Do_F_TurkceOnar()
    ValueTool "mojibake", TX("{h} (onar\u0131lm\u0131\u015F)"), "", ""
End Sub

Public Sub F_BuyukTr()
    BeginStep "F_BuyukTr"
    Do_F_BuyukTr
    EndStep
End Sub

Private Sub Do_F_BuyukTr()
    ValueTool "upperTr", TX("{h} (B\u00DCY\u00DCK)"), "", ""
End Sub

Public Sub F_KucukTr()
    BeginStep "F_KucukTr"
    Do_F_KucukTr
    EndStep
End Sub

Private Sub Do_F_KucukTr()
    ValueTool "lowerTr", TX("{h} (k\u00FC\u00E7\u00FCk)"), "", ""
End Sub

Public Sub F_DuzgunTr()
    BeginStep "F_DuzgunTr"
    Do_F_DuzgunTr
    EndStep
End Sub

Private Sub Do_F_DuzgunTr()
    ValueTool "properTr", TX("{h} (d\u00FCzg\u00FCn)"), "", ""
End Sub

Public Sub F_TarihOnar()
    BeginStep "F_TarihOnar"
    Do_F_TarihOnar
    EndStep
End Sub

Private Sub Do_F_TarihOnar()
    ValueTool "dateFix", "{h} (tarih)", "", ""
End Sub

Public Sub F_Arasi()
    BeginStep "F_Arasi"
    Do_F_Arasi
    EndStep
End Sub

Private Sub Do_F_Arasi()
    Dim a As String, b As String
    If Not AskText(LX(TX("Ba\u015Flang\u0131\u00E7 i\u015Fareti?")), "(", a) Then Exit Sub
    If Not AskText(LX(TX("Biti\u015F i\u015Fareti?")), ")", b) Then Exit Sub
    ValueTool "between", TX("{h} aras\u0131"), a, b
End Sub

Public Sub F_SifirTamamla()
    BeginStep "F_SifirTamamla"
    Do_F_SifirTamamla
    EndStep
End Sub

Private Sub Do_F_SifirTamamla()
    Dim n As String
    If Not AskText(LX(TX("Toplam ka\u00E7 karakter olsun?")), "5", n) Then Exit Sub
    If Not IsDigitsOnly(n) Then Exit Sub
    ValueTool "pad", TX("{h} (s\u0131f\u0131rl\u0131)"), n, ""
End Sub

Public Sub F_SayiYazi()
    BeginStep "F_SayiYazi"
    Do_F_SayiYazi
    EndStep
End Sub

Private Sub Do_F_SayiYazi()
    Dim u As String
    If Not AskText(LX(TX("Sonuna ne eklensin? (\u00F6rnek: TL)")), "TL", u) Then Exit Sub
    ValueTool "words", TX("{h} (yaz\u0131yla)"), u, ""
End Sub

Public Sub F_YerineKoy()
    BeginStep "F_YerineKoy"
    Do_F_YerineKoy
    EndStep
End Sub


' ---------- Ek formuller ----------

Private Sub Do_F_YerineKoy()
    Dim a As String, b As String
    If Not AskText(LX(TX("De\u011Fi\u015Ftirilecek metin?")), "", a) Then Exit Sub
    If Not AskText(LX(TX("Yerine ne yaz\u0131ls\u0131n?")), "", b) Then Exit Sub
    ColumnFormula "SUBSTITUTE({x}," & QuoteText(a) & "," & QuoteText(b) & ")", TX("{h} (de\u011Fi\u015Fmi\u015F)"), ""
End Sub

Public Sub F_Temizle()
    BeginStep "F_Temizle"
    Do_F_Temizle
    EndStep
End Sub

Private Sub Do_F_Temizle()
    ColumnFormula "TRIM(CLEAN({x}))", "{h} (temiz)", ""
End Sub

Public Sub F_Mutlak()
    BeginStep "F_Mutlak"
    Do_F_Mutlak
    EndStep
End Sub

Private Sub Do_F_Mutlak()
    ColumnFormula "ABS({x})", "{h} mutlak", ""
End Sub

Public Sub F_Tamsayi()
    BeginStep "F_Tamsayi"
    Do_F_Tamsayi
    EndStep
End Sub

Private Sub Do_F_Tamsayi()
    ColumnFormula "INT({x})", "{h} tam", "0"
End Sub

Public Sub F_YukariYuvarla()
    BeginStep "F_YukariYuvarla"
    Do_F_YukariYuvarla
    EndStep
End Sub

Private Sub Do_F_YukariYuvarla()
    ColumnWithNumber "ROUNDUP({x},{n})", LX(TX("Virg\u00FClden sonra basamak?")), "0", TX("{h} (yukar\u0131)")
End Sub

Public Sub F_AsagiYuvarla()
    BeginStep "F_AsagiYuvarla"
    Do_F_AsagiYuvarla
    EndStep
End Sub

Private Sub Do_F_AsagiYuvarla()
    ColumnWithNumber "ROUNDDOWN({x},{n})", LX(TX("Virg\u00FClden sonra basamak?")), "0", TX("{h} (a\u015Fa\u011F\u0131)")
End Sub

Public Sub F_Mod()
    BeginStep "F_Mod"
    Do_F_Mod
    EndStep
End Sub

Private Sub Do_F_Mod()
    ColumnWithNumber "MOD({x},{n})", LX(TX("Ka\u00E7a b\u00F6l\u00FCns\u00FCn?")), "2", "{h} kalan"
End Sub

Public Sub F_Ceyrek()
    BeginStep "F_Ceyrek"
    Do_F_Ceyrek
    EndStep
End Sub

Private Sub Do_F_Ceyrek()
    ColumnFormula "ROUNDUP(MONTH({x})/3,0)", TX("{h} \u00E7eyrek"), "0"
End Sub

Public Sub F_Hafta()
    BeginStep "F_Hafta"
    Do_F_Hafta
    EndStep
End Sub

Private Sub Do_F_Hafta()
    ColumnFormula "WEEKNUM({x},21)", "{h} hafta", "0"
End Sub

Public Sub F_HaftaGunu()
    BeginStep "F_HaftaGunu"
    Do_F_HaftaGunu
    EndStep
End Sub

Private Sub Do_F_HaftaGunu()
    ColumnFormula "WEEKDAY({x},2)", TX("{h} haftan\u0131n g\u00FCn\u00FC"), "0"
End Sub

Public Sub F_AySonu()
    BeginStep "F_AySonu"
    Do_F_AySonu
    EndStep
End Sub

Private Sub Do_F_AySonu()
    ColumnFormula "EOMONTH({x},0)", "{h} ay sonu", "dd.mm.yyyy"
End Sub

Public Sub F_AyEkle()
    BeginStep "F_AyEkle"
    Do_F_AyEkle
    EndStep
End Sub

Private Sub Do_F_AyEkle()
    ColumnWithNumber "EDATE({x},{n})", LX(TX("Ka\u00E7 ay eklensin?")), "1", "{h} +{n} ay"
End Sub

Public Sub F_YinelenenSay()
    BeginStep "F_YinelenenSay"
    Do_F_YinelenenSay
    EndStep
End Sub

Private Sub Do_F_YinelenenSay()
    ColumnFormula "COUNTIF({col},{x})", TX("{h} tekrar say\u0131s\u0131"), "0"
End Sub

Public Sub F_ArtiYuzde()
    BeginStep "F_ArtiYuzde"
    Do_F_ArtiYuzde
    EndStep
End Sub

Private Sub Do_F_ArtiYuzde()
    Dim n As String, lit0 As String
    If Not AskText(LX(TX("Y\u00FCzde ka\u00E7 eklensin? D\u00FC\u015Fmek i\u00E7in eksi yaz.")), "20", n) Then Exit Sub
    lit0 = NumberLiteral(n)
    If Len(lit0) = 0 Then Exit Sub
    ColumnFormula "{x}*(1+" & lit0 & "/100)", "{h} %" & n, ""
End Sub

Public Sub F_Aralik()
    BeginStep "F_Aralik"
    Do_F_Aralik
    EndStep
End Sub

Private Sub Do_F_Aralik()
    Dim rule As String, f As String, t As TableCtx, target As Object, col As Long, h As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    If Not AskText(LX(TX("Aral\u0131k kural\u0131. B\u00FCy\u00FCkten k\u00FC\u00E7\u00FC\u011Fe yaz, s\u0131n\u0131r:sonu\u00E7 bi\u00E7iminde:")) & vbCrLf & "90:A;70:B;0:C", "90:A;70:B;0:C", rule) Then Exit Sub
    f = BandsFormula(RowRef(t, col), rule)
    If Len(f) = 0 Then
        Say LX(TX("Kural anla\u015F\u0131lamad\u0131. \u00D6rnek: 90:A;70:B;0:C"))
        Exit Sub
    End If
    h = HeaderOf(t, col) & LX(TX(" aral\u0131\u011F\u0131"))
    Finish NewColumn(t, h, f, "", target), h
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_IsGunu()
    BeginStep "F_IsGunu"
    Do_F_IsGunu
    EndStep
End Sub

Private Sub Do_F_IsGunu()
    Dim t As TableCtx, c1 As Long, c2 As Long, target As Object
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c1 = Application.ActiveCell.Column
    If Not PickSameSheet(t, HeaderOf(t, c1) & LX(TX(" ba\u015Flang\u0131\u00E7 kabul edildi. Biti\u015F tarihi s\u00FCtunundan bir h\u00FCcre se\u00E7.")), c2) Then Exit Sub
    Finish NewColumn(t, LX(TX("\u0130\u015F g\u00FCn\u00FC")), "=NETWORKDAYS(" & RowRef(t, c1) & "," & RowRef(t, c2) & ")", "0", target), LX(TX("\u0130\u015F g\u00FCn\u00FC"))
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_EsitMi()
    BeginStep "F_EsitMi"
    Do_F_EsitMi
    EndStep
End Sub

Private Sub Do_F_EsitMi()
    Dim t As TableCtx, c1 As Long, c2 As Long, target As Object, h As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c1 = Application.ActiveCell.Column
    If Not PickSameSheet(t, LX(TX("Kar\u015F\u0131la\u015Ft\u0131r\u0131lacak s\u00FCtundan bir h\u00FCcre se\u00E7.")), c2) Then Exit Sub
    h = LX(TX("Ayn\u0131 m\u0131?"))
    Finish NewColumn(t, h, "=IF(EXACT(" & RowRef(t, c1) & "," & RowRef(t, c2) & TX("),""Ayn\u0131"",""Farkl\u0131"")"), "", target), h
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_Caprazara()
    BeginStep "F_Caprazara"
    Do_F_Caprazara
    EndStep
End Sub

Private Sub Do_F_Caprazara()
    ' 365 ve 2021'de CAPRAZARA, eski surumde ayni isi yapan INDIS+KACINCI
    Dim t As TableCtx, keyCol As Long, cKey As Object, cRet As Object, fb As String, whole As Boolean, r1 As Long, r2 As Long, ws As Object, f As String, h As String, target As Object, keyR As String, retR As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    keyCol = Application.ActiveCell.Column
    Set cKey = PickCell(HeaderOf(t, keyCol) & LX(TX(" aranacak. E\u015Fle\u015Fen s\u00FCtundan bir h\u00FCcre se\u00E7. Ba\u015Fka sayfa da olabilir.")))
    If cKey Is Nothing Then Exit Sub
    Set cRet = PickCell(LX(TX("Getirilecek s\u00FCtundan bir h\u00FCcre se\u00E7.")))
    If cRet Is Nothing Then Exit Sub
    If Not AskText(LX(TX("Bulunamazsa ne yazs\u0131n?")), "", fb) Then Exit Sub
    Set ws = cKey.Worksheet
    whole = ColumnIsClean(cKey) And ColumnIsClean(cRet)
    DataRows cKey, r1, r2
    keyR = SpanRef(ws, cKey.Column, cKey.Column, whole, r1, r2, t.outWs)
    retR = SpanRef(ws, cRet.Column, cRet.Column, whole, r1, r2, t.outWs)
    If HasXlookup() Then
        f = "=XLOOKUP(" & RowRef(t, keyCol) & "," & keyR & "," & retR & IIf(Len(fb) > 0, "," & Lit(fb), "") & ")"
    Else
        f = FIndexMatch(RowRef(t, keyCol), keyR, retR, fb)
    End If
    h = CStr(ws.Cells(cRet.CurrentRegion.Row, cRet.Column).Text)
    If Len(h) = 0 Then h = LX(TX("Sonu\u00E7"))
    Finish NewColumn(t, h, f, "", target), h
    Exit Sub
Fail:
    Oops
End Sub

Private Function HasXlookup() As Boolean
    Dim v As Variant
    On Error Resume Next
    v = Application.Evaluate("XLOOKUP(1,{1},{1})")
    HasXlookup = Not IsError(v)
    If Err.Number <> 0 Then HasXlookup = False
    Err.Clear
    On Error GoTo 0
End Function

Public Sub F_Medyan()
    BeginStep "F_Medyan"
    Do_F_Medyan
    EndStep
End Sub

Private Sub Do_F_Medyan()
    SummaryRow "MEDIAN", LX("Medyan")
End Sub

Public Sub F_StdSapma()
    BeginStep "F_StdSapma"
    Do_F_StdSapma
    EndStep
End Sub

Private Sub Do_F_StdSapma()
    SummaryRow "STDEV", LX("Standart sapma")
End Sub

Public Sub F_AltToplam()
    BeginStep "F_AltToplam"
    Do_F_AltToplam
    EndStep
End Sub

Private Sub Do_F_AltToplam()
    ' Suzgecle gizlenen satirlari saymayan toplam
    SummaryRowSub
End Sub

Private Sub SummaryRowSub()
    Dim t As TableCtx, c As Long, rowN As Long, L As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c = Application.ActiveCell.Column
    rowN = t.lastRow + 1
    If Len(CStr(t.ws.Cells(rowN, c).Formula)) > 0 Then
        Say LX(TX("Tablonun hemen alt\u0131ndaki h\u00FCcre dolu."))
        Exit Sub
    End If
    SaveUndo t.ws.Cells(rowN, c)
    L = ColLetters(c)
    t.ws.Cells(rowN, c).Formula = "=SUBTOTAL(109," & L & t.firstRow & ":" & L & t.lastRow & ")"
    t.ws.Cells(rowN, c).Font.Bold = True
    Exit Sub
Fail:
    Oops
End Sub


' ---------- Secim uzerinde calisan araclar ----------

Private Function WorkRange() As Object
    ' Secim tek hucreyse aktif tablo, degilse secim
    If TypeName(Application.Selection) <> "Range" Then Exit Function
    If Application.Selection.Cells.Count = 1 Then
        Set WorkRange = Application.ActiveCell.CurrentRegion
    Else
        Set WorkRange = Application.Intersect(Application.Selection, Application.ActiveSheet.UsedRange)
    End If
End Function


Private Sub InPlace(ByVal fn As String)
    Dim rng As Object, c As Object, n As Long, nv As Variant
    On Error GoTo Fail
    Set rng = WorkRange()
    If rng Is Nothing Then Exit Sub
    SaveUndo rng
    Application.ScreenUpdating = False
    For Each c In rng.Cells
        If Not c.HasFormula And Not IsError(c.Value) And Not IsEmpty(c.Value) Then
            Select Case fn
                Case "trim"
                    If VarType(c.Value) = vbString Then
                        nv = CleanInvisible(CStr(c.Value))
                        If nv <> c.Value Then
                            c.Value = "'" & nv
                            n = n + 1
                        End If
                    End If
                Case "tonum"
                    If VarType(c.Value) = vbString Then
                        If LooksNumeric(CStr(c.Value)) Then
                            nv = ParseNum(CStr(c.Value), IIf(DecimalVote(CStr(c.Value)) = ".", ".", ","))
                            If Not IsEmpty(nv) Then
                                c.NumberFormat = "General"
                                c.Value = nv
                                n = n + 1
                            End If
                        End If
                    End If
                Case "todate"
                    If VarType(c.Value) = vbString Then
                        nv = ParseDateText(CStr(c.Value), "dmy")
                        If Not IsEmpty(nv) Then
                            c.NumberFormat = "dd.mm.yyyy"
                            c.Value = nv
                            n = n + 1
                        End If
                    End If
                Case "mojibake"
                    If VarType(c.Value) = vbString Then
                        nv = FixMojibake(CStr(c.Value))
                        If nv <> c.Value Then
                            c.Value = "'" & nv
                            n = n + 1
                        End If
                    End If
                Case "bullet"
                    c.Value = "'" & ChrW$(8226) & " " & CStr(c.Value)
                    n = n + 1
            End Select
        End If
    Next c
    Application.ScreenUpdating = True
    Say n & LX(TX(" h\u00FCcre de\u011Fi\u015Fti. Ctrl+Z ile geri alabilirsin."))
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub


Public Sub X_KirpYerinde()
    InPlace "trim"
End Sub

Public Sub X_SayiyaYerinde()
    InPlace "tonum"
End Sub

Public Sub X_TurkceYerinde()
    InPlace "mojibake"
End Sub

Public Sub X_Madde()
    InPlace "bullet"
End Sub


Public Sub X_AsagiDoldur()
    ' Birlestirilmis hucreler cozulur, bosluklar ustteki degerle dolar
    Dim rng As Object, c As Object, col As Long, r As Long, area As Object, n As Long, ws As Object, first As Long, last As Long
    On Error GoTo Fail
    Set rng = WorkRange()
    If rng Is Nothing Then Exit Sub
    ' Tek hucre seciliyse yalniz o sutun doldurulur, tablonun baska bosluklarina dokunulmaz
    If Application.Selection.Cells.Count = 1 Then Set rng = Application.Intersect(rng, Application.ActiveCell.EntireColumn)
    Set ws = rng.Worksheet
    SaveUndo rng
    Application.ScreenUpdating = False
    Application.DisplayAlerts = False
    rng.UnMerge
    Application.DisplayAlerts = True
    first = rng.Row + 1
    last = rng.Row + rng.Rows.Count - 1
    For col = rng.Column To rng.Column + rng.Columns.Count - 1
        For r = first To last
            If IsEmpty(ws.Cells(r, col).Value) And Not IsEmpty(ws.Cells(r - 1, col).Value) Then
                ws.Cells(r, col).Value = ws.Cells(r - 1, col).Value
                n = n + 1
            End If
        Next r
    Next col
    Application.ScreenUpdating = True
    Say n & LX(TX(" bo\u015F h\u00FCcre \u00FCstteki de\u011Ferle doldu."))
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub


Private Sub DeleteBlanks(ByVal rows As Boolean)
    Dim rng As Object, i As Long, n As Long, ws As Object
    On Error GoTo Fail
    Set rng = Application.ActiveSheet.UsedRange
    Set ws = rng.Worksheet
    If Not AskYesUI(IIf(rows, TX("Tamamen bo\u015F sat\u0131rlar"), TX("Tamamen bo\u015F s\u00FCtunlar")) & LX(TX(" silinsin mi? Bu i\u015Flem Ctrl+Z ile geri al\u0131namaz."))) Then Exit Sub
    If rows Then
        For i = rng.Row + rng.Rows.Count - 1 To rng.Row Step -1
            If Application.WorksheetFunction.CountA(ws.Rows(i)) = 0 Then
                ws.Rows(i).Delete
                n = n + 1
            End If
        Next i
    Else
        For i = rng.Column + rng.Columns.Count - 1 To rng.Column Step -1
            If Application.WorksheetFunction.CountA(ws.Columns(i)) = 0 Then
                ws.Columns(i).Delete
                n = n + 1
            End If
        Next i
    End If
    Say n & TX(" bo\u015F ") & IIf(rows, LX(TX("sat\u0131r")), LX(TX("s\u00FCtun"))) & LX(" silindi.")
    Exit Sub
Fail:
    Oops
End Sub


Public Sub X_BaslikTemizle()
    Dim t As TableCtx, c As Long, n As Long, s As String, ns As String, keep As String
    On Error GoTo Fail
    keep = mOutMode
    mOutMode = "right"
    If Not GetTable(t) Then
        mOutMode = keep
        Exit Sub
    End If
    mOutMode = keep
    If t.hdrRow = 0 Then Exit Sub
    SaveUndo t.ws.Range(t.ws.Cells(t.hdrRow, t.firstCol), t.ws.Cells(t.hdrRow, t.lastCol))
    For c = t.firstCol To t.lastCol
        s = CStr(t.ws.Cells(t.hdrRow, c).Value)
        ns = CleanInvisible(s)
        If Len(ns) = 0 Then ns = TX("S\u00FCtun ") & (c - t.firstCol + 1)
        ns = ProperTrText(ns)
        If ns <> s Then
            t.ws.Cells(t.hdrRow, c).Value = "'" & ns
            n = n + 1
        End If
    Next c
    Say n & LX(TX(" ba\u015Fl\u0131k d\u00FCzeltildi."))
    Exit Sub
Fail:
    Oops
End Sub


Public Sub X_YinelenenVurgula()
    Dim rng As Object, fc As Object
    On Error GoTo Fail
    If TypeName(Application.Selection) <> "Range" Then Exit Sub
    Set rng = Application.Selection
    If rng.Cells.Count = 1 Then Set rng = Application.ActiveCell.EntireColumn
    Set fc = rng.FormatConditions.AddUniqueValues
    fc.DupeUnique = 1
    fc.Interior.Color = RGB(255, 217, 102)
    Exit Sub
Fail:
    Oops
End Sub


Public Sub X_SatirRenklendir()
    ' Kosullu bicim formulu Excel diline gore degistigi icin dogrudan boyanir
    Dim rng As Object, r As Long
    On Error GoTo Fail
    Set rng = Application.ActiveCell.CurrentRegion
    Application.ScreenUpdating = False
    For r = 2 To rng.Rows.Count Step 2
        rng.Rows(r).Interior.Color = RGB(238, 241, 245)
    Next r
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub


' ---------- Karsilastirma ve ozet: yeni sayfaya ----------

Private Function NewReport(ByVal baseName As String) As Object
    Dim wb As Object, nm As String, i As Long, ws As Object
    Set wb = Application.ActiveWorkbook
    nm = baseName
    i = 1
    Do While Not FindInBook(wb.Worksheets(1), nm) Is Nothing
        i = i + 1
        nm = baseName & " " & i
    Loop
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = nm
    Set NewReport = ws
End Function


Private Sub HeaderRow(ByVal ws As Object, ByVal r As Long, ByVal items As Variant)
    Dim i As Long
    For i = 0 To UBound(items)
        ws.Cells(r, i + 1).Value = "'" & items(i)
        ws.Cells(r, i + 1).Font.Bold = True
    Next i
End Sub


Private Function ActiveColumnValues(ByRef t As TableCtx, ByVal col As Long) As Variant
    ActiveColumnValues = ColumnArray(t.ws.Range(t.ws.Cells(t.firstRow, col), t.ws.Cells(t.lastRow, col)))
End Function


Public Sub X_ListeKarsilastir()
    Dim t As TableCtx, col As Long, other As Object, v As Variant, o As Variant, r As Long, a As Object, b As Object, ws As Object, onlyA As Long, onlyB As Long, both As Long, k As String, r1 As Long, r2 As Long, keep As String
    On Error GoTo Fail
    keep = mOutMode
    mOutMode = "right"
    If Not GetTable(t) Then
        mOutMode = keep
        Exit Sub
    End If
    mOutMode = keep
    col = Application.ActiveCell.Column
    Set other = AskCellUI(LX(TX("Kar\u015F\u0131la\u015Ft\u0131r\u0131lacak listenin s\u00FCtunundan bir h\u00FCcre se\u00E7. Ba\u015Fka sayfa veya a\u00E7\u0131k dosya olabilir.")))
    If other Is Nothing Then Exit Sub
    v = ActiveColumnValues(t, col)
    DataRows other, r1, r2
    o = ColumnArray(other.Worksheet.Range(other.Worksheet.Cells(r1, other.Column), other.Worksheet.Cells(r2, other.Column)))
    Set a = NewSet()
    Set b = NewSet()
    Set ws = NewReport("Karsilastirma")
    HeaderRow ws, 1, Array(LX(TX("Yaln\u0131z bu listede")), LX(TX("Yaln\u0131z di\u011Fer listede")), LX(TX("\u0130kisinde de")))
    For r = 1 To UBound(o, 1)
        k = NormKey(o(r, 1))
        If Len(k) > 0 Then IndexPut b, k, 1
    Next r
    For r = 1 To UBound(v, 1)
        k = NormKey(v(r, 1))
        If Len(k) > 0 And IndexGet(a, k) = 0 Then
            IndexPut a, k, 1
            If IndexGet(b, k) > 0 Then
                both = both + 1
                ws.Cells(both + 1, 3).Value = v(r, 1)
            Else
                onlyA = onlyA + 1
                ws.Cells(onlyA + 1, 1).Value = v(r, 1)
            End If
        End If
    Next r
    Dim seenB As Object
    Set seenB = NewSet()
    For r = 1 To UBound(o, 1)
        k = NormKey(o(r, 1))
        If Len(k) > 0 And IndexGet(a, k) = 0 And IndexGet(seenB, k) = 0 Then
            IndexPut seenB, k, 1
            onlyB = onlyB + 1
            ws.Cells(onlyB + 1, 2).Value = o(r, 1)
        End If
    Next r
    ws.Columns("A:C").AutoFit
    Say LX(TX("Yaln\u0131z bu listede: ")) & onlyA & vbCrLf & LX(TX("Yaln\u0131z di\u011Fer listede: ")) & onlyB & vbCrLf & LX(TX("\u0130kisinde de: ")) & both
    Exit Sub
Fail:
    Oops
End Sub


Public Function CleanSheetName(ByVal s As String) As String
    Dim i As Long, ch As String, r As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr("\/?*[]:", ch) = 0 Then r = r & ch
    Next i
    If Len(Trim$(r)) = 0 Then r = LX("Sayfa")
    CleanSheetName = Trim$(r)
End Function


Public Sub X_PivotAc()
    ' Aylar ayri sutunlardaysa uzun bicime cevirir
    Dim t As TableCtx, ans As String, keepN As Long, ws As Object, r As Long, c As Long, o As Long, i As Long, keep As String, v As Variant, nC As Long, nR As Long
    On Error GoTo Fail
    keep = mOutMode
    mOutMode = "right"
    If Not GetTable(t) Then
        mOutMode = keep
        Exit Sub
    End If
    mOutMode = keep
    If t.hdrRow = 0 Then Exit Sub
    If Not AskTextUI(LX(TX("Soldan ka\u00E7 s\u00FCtun sabit kals\u0131n? Geri kalanlar alt alta a\u00E7\u0131l\u0131r.")), "1", ans) Then Exit Sub
    If Not IsDigitsOnly(ans) Then Exit Sub
    keepN = CLng(ans)
    nC = t.lastCol - t.firstCol + 1
    nR = t.lastRow - t.firstRow + 1
    If keepN < 1 Or keepN >= nC Then Exit Sub
    v = t.ws.Range(t.ws.Cells(t.hdrRow, t.firstCol), t.ws.Cells(t.lastRow, t.lastCol)).Value
    Set ws = NewReport(LX("Uzun"))
    For i = 1 To keepN
        ws.Cells(1, i).Value = v(1, i)
    Next i
    ws.Cells(1, keepN + 1).Value = LX(TX("Ba\u015Fl\u0131k"))
    ws.Cells(1, keepN + 2).Value = LX(TX("De\u011Fer"))
    Application.ScreenUpdating = False
    Dim nOut As Long, out0 As Variant
    For r = 2 To nR + 1
        For c = keepN + 1 To nC
            If Not IsEmpty(v(r, c)) Then nOut = nOut + 1
        Next c
    Next r
    If nOut = 0 Then
        Application.ScreenUpdating = True
        Exit Sub
    End If
    ReDim out0(1 To nOut, 1 To keepN + 2)
    o = 0
    For r = 2 To nR + 1
        For c = keepN + 1 To nC
            If Not IsEmpty(v(r, c)) Then
                o = o + 1
                For i = 1 To keepN
                    out0(o, i) = v(r, i)
                Next i
                out0(o, keepN + 1) = v(1, c)
                out0(o, keepN + 2) = v(r, c)
            End If
        Next c
    Next r
    ws.Range(ws.Cells(2, 1), ws.Cells(nOut + 1, keepN + 2)).Value = out0
    o = nOut + 1
    ws.Columns.AutoFit
    Application.ScreenUpdating = True
    Say (o - 1) & LX(TX(" sat\u0131r yaz\u0131ld\u0131."))
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub


Private Sub SelectSpecial(ByVal cellType As Long, ByVal valueType As Variant, ByVal label As String)
    Dim rng As Object, found As Object
    On Error Resume Next
    Set rng = Application.ActiveSheet.UsedRange
    If IsEmpty(valueType) Then
        Set found = rng.SpecialCells(cellType)
    Else
        Set found = rng.SpecialCells(cellType, valueType)
    End If
    On Error GoTo 0
    If found Is Nothing Then
        Say T2(LX("Bu sayfada ") & label & LX(" yok."), "No " & label & " on this sheet.")
    Else
        found.Select
        Say found.Cells.Count & " " & label & LX(TX(" se\u00E7ildi."))
    End If
End Sub


Public Sub X_HataliSec()
    SelectSpecial -4123, 16, LX(TX("hatal\u0131 form\u00FCl"))
End Sub

Public Sub X_SabitSec()
    SelectSpecial 2, Empty, LX(TX("sabit de\u011Ferli h\u00FCcre"))
End Sub

Public Sub X_MetinSayiSec()
    Dim rng As Object, c As Object, u As Object, n As Long
    On Error GoTo Fail
    For Each c In Application.ActiveSheet.UsedRange.Cells
        If VarType(c.Value) = vbString Then
            If LooksNumeric(CStr(c.Value)) Then
                If u Is Nothing Then Set u = c Else Set u = Application.Union(u, c)
                n = n + 1
            End If
        End If
    Next c
    If u Is Nothing Then
        Say LX(TX("Metin olarak kay\u0131tl\u0131 say\u0131 yok."))
    Else
        u.Select
        Say n & LX(TX(" h\u00FCcre metin olarak kay\u0131tl\u0131 say\u0131. Say\u0131ya \u00E7evir arac\u0131n\u0131 kullanabilirsin."))
    End If
    Exit Sub
Fail:
    Oops
End Sub


' Komsu satirlarin formul deseninden sapan hucreler
Public Function OutlierIndex(ByRef patterns() As String, ByVal n As Long) As String
    Dim i As Long, out As String
    For i = 2 To n - 1
        If Len(patterns(i)) > 0 Then
            If patterns(i) <> patterns(i - 1) And patterns(i) <> patterns(i + 1) And patterns(i - 1) = patterns(i + 1) And Len(patterns(i - 1)) > 0 Then out = out & i & ","
        End If
    Next i
    OutlierIndex = out
End Function


Private Function InconsistentCells(ByVal ws As Object) As Object
    Dim rng As Object, col As Long, r As Long, n As Long, pats() As String, cc As Object, u As Object, p As Variant, i As Long
    Set rng = ws.UsedRange
    n = rng.Rows.Count
    If n < 3 Then Exit Function
    ReDim pats(1 To n)
    For col = rng.Column To rng.Column + rng.Columns.Count - 1
        For r = 1 To n
            Set cc = ws.Cells(rng.Row + r - 1, col)
            If cc.HasFormula Then pats(r) = cc.FormulaR1C1 Else pats(r) = ""
        Next r
        p = Split(OutlierIndex(pats, n), ",")
        For i = 0 To UBound(p)
            If Len(p(i)) > 0 Then
                Set cc = ws.Cells(rng.Row + CLng(p(i)) - 1, col)
                If u Is Nothing Then Set u = cc Else Set u = Application.Union(u, cc)
            End If
        Next i
    Next col
    Set InconsistentCells = u
End Function


Public Sub X_TutarsizSec()
    Dim u As Object
    On Error GoTo Fail
    Set u = InconsistentCells(Application.ActiveSheet)
    If u Is Nothing Then
        Say LX(TX("Kom\u015Fular\u0131ndan farkl\u0131 form\u00FCl bulunamad\u0131."))
    Else
        u.Select
        Say u.Cells.Count & LX(TX(" h\u00FCcrenin form\u00FCl\u00FC kom\u015Fular\u0131ndan farkl\u0131."))
    End If
    Exit Sub
Fail:
    Oops
End Sub


Public Sub X_DenetimRaporu()
    Dim wb As Object, ws As Object, rep As Object, r As Long, c As Object, nF As Long, nE As Long, links As Variant, i As Long, n As Object, u As Object, addText As String
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Application.ScreenUpdating = False
    Set rep = NewReport(LX("Denetim"))
    HeaderRow rep, 1, Array(LX(TX("T\u00FCr")), LX("Sayfa"), LX(TX("H\u00FCcre")), LX(TX("Ayr\u0131nt\u0131")))
    r = 1
    For Each ws In wb.Worksheets
        If ws.Name <> rep.Name Then
            If ws.Visible <> -1 Then
                r = r + 1
                rep.Cells(r, 1).Value = LX("Gizli sayfa")
                rep.Cells(r, 2).Value = "'" & ws.Name
            End If
            If ws.ProtectContents Then
                r = r + 1
                rep.Cells(r, 1).Value = LX(TX("Korumal\u0131 sayfa"))
                rep.Cells(r, 2).Value = "'" & ws.Name
            End If
            If ws.Visible = -1 Or Left$(ws.Name, 5) <> "Panom" Then
                For Each c In ws.UsedRange.Cells
                    If c.HasFormula Then
                        nF = nF + 1
                        If IsError(c.Value) Then
                            nE = nE + 1
                            If r < 2000 Then
                                r = r + 1
                                rep.Cells(r, 1).Value = LX(TX("Hatal\u0131 form\u00FCl"))
                                rep.Cells(r, 2).Value = "'" & ws.Name
                                rep.Cells(r, 3).Value = "'" & c.Address(False, False)
                                rep.Cells(r, 4).Value = "'" & c.Text & "  " & c.Formula
                            End If
                        End If
                    End If
                Next c
                Set u = Nothing
                Set u = InconsistentCells(ws)
                If Not u Is Nothing Then
                    For Each c In u.Cells
                        If r < 2000 Then
                            r = r + 1
                            rep.Cells(r, 1).Value = LX(TX("Tutars\u0131z form\u00FCl"))
                            rep.Cells(r, 2).Value = "'" & ws.Name
                            rep.Cells(r, 3).Value = "'" & c.Address(False, False)
                            rep.Cells(r, 4).Value = "'" & c.Formula
                        End If
                    Next c
                End If
            End If
        End If
    Next ws
    On Error Resume Next
    links = wb.LinkSources(1)
    If IsArray(links) Then
        For i = LBound(links) To UBound(links)
            r = r + 1
            rep.Cells(r, 1).Value = LX(TX("D\u0131\u015F ba\u011Flant\u0131"))
            rep.Cells(r, 4).Value = "'" & links(i)
        Next i
    End If
    For Each n In wb.Names
        If InStr(n.RefersTo, "#REF!") > 0 Or InStr(n.RefersTo, TX("#BA\u015EV!")) > 0 Then
            r = r + 1
            rep.Cells(r, 1).Value = LX("Bozuk ad")
            rep.Cells(r, 4).Value = "'" & n.Name
        End If
    Next n
    On Error GoTo Fail
    rep.Cells(r + 2, 1).Value = LX(TX("Toplam form\u00FCl: ")) & nF & LX(TX(", hatal\u0131: ")) & nE
    rep.Columns.AutoFit
    Application.ScreenUpdating = True
    rep.Activate
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub


Public Sub X_GizliSayfalarAc()
    Dim ws As Object, n As Long
    On Error GoTo Fail
    For Each ws In Application.ActiveWorkbook.Worksheets
        If ws.Visible <> -1 And Left$(ws.Name, 5) <> "Panom" Then
            ws.Visible = -1
            n = n + 1
        End If
    Next ws
    Say n & LX(TX(" gizli sayfa a\u00E7\u0131ld\u0131."))
    Exit Sub
Fail:
    Oops
End Sub


' ---------- Pratik ----------

Public Sub X_RengeGoreSay()
    Dim ref As Object, rng As Object, c As Object, n As Long, tot As Double, col As Long
    On Error GoTo Fail
    Set ref = AskCellUI(LX(TX("Rengi \u00F6rnek al\u0131nacak h\u00FCcreyi se\u00E7.")))
    If ref Is Nothing Then Exit Sub
    Set rng = Application.Selection
    If rng.Cells.Count = 1 Then Set rng = Application.ActiveCell.CurrentRegion
    col = ref.Interior.Color
    For Each c In rng.Cells
        If c.Interior.Color = col Then
            n = n + 1
            If VarType(c.Value) = vbDouble Or VarType(c.Value) = vbCurrency Then tot = tot + c.Value
        End If
    Next c
    Say LX("Bu renkte ") & n & LX(TX(" h\u00FCcre var. Say\u0131lar\u0131n toplam\u0131: ")) & Format$(tot, "#,##0.##")
    Exit Sub
Fail:
    Oops
End Sub


Public Sub X_PdfAktar()
    Dim wb As Object, target As Variant
    On Error GoTo Fail
    target = Application.GetSaveAsFilename(InitialFileName:=Application.ActiveSheet.Name & ".pdf", FileFilter:="PDF,*.pdf")
    If VarType(target) = vbBoolean Then Exit Sub
    Application.ActiveSheet.ExportAsFixedFormat Type:=0, Filename:=CStr(target), OpenAfterPublish:=True
    Exit Sub
Fail:
    Oops
End Sub


' ---------- Sik kullanilan ek formuller ----------

Private Function ExtraCommands() As Variant
    ExtraCommands = Array("F_Bul|BUL: metnin konumu", TX("F_Oncesi|\u0130\u015Faretten \u00F6ncesi"), TX("F_Sonrasi|\u0130\u015Faretten sonras\u0131"), TX("F_IlkKelime|\u0130lk kelime"), "F_SonKelime|Son kelime", TX("F_KelimeSay|Kelime say\u0131s\u0131"), _
        TX("F_BosMu|Bo\u015F mu"), TX("F_SayiMi|Say\u0131 m\u0131 (ESAYIYSA)"), TX("F_Arada|\u0130ki de\u011Fer aras\u0131nda m\u0131"), TX("F_Esle|De\u011Ferleri e\u015Fle (i\u00E7 i\u00E7e E\u011EER)"), _
        TX("F_IkiSutun|\u0130ki s\u00FCtun: topla, \u00E7\u0131kar, \u00E7arp, b\u00F6l"), TX("F_SatirHesap|Sat\u0131r hesab\u0131: topla, ortalama, en b\u00FCy\u00FCk, en k\u00FC\u00E7\u00FCk"), TX("F_Karekok|KAREK\u00D6K"), "F_Kuvvet|KUVVET", "F_Tavan|TAVANAYUVARLA", "F_Taban|TABANAYUVARLA", _
        TX("F_AyAdi|Ay ad\u0131"), TX("F_GunAdi|G\u00FCn ad\u0131"), TX("F_YilAy|Y\u0131l ve ay"), TX("F_IsGunuEkle|\u0130\u015EG\u00DCN\u00DC: i\u015F g\u00FCn\u00FC ekle"), TX("F_TarihYap|TAR\u0130H: y\u0131l, ay, g\u00FCnden tarih"), TX("F_Yas|Ya\u015F veya k\u0131dem (y\u0131l)"), _
        TX("F_Kur|Kurla \u00E7evir (kuru sen yazars\u0131n)"), "F_KdvDahil|KDV dahil tutar", TX("F_KdvHaric|KDV hari\u00E7 tutar"), TX("F_Taksit|DEVRESEL_\u00D6DEME: ayl\u0131k taksit"), _
        TX("F_EnCok|EN\u00C7OK_OLAN"), "F_Varyans|VAR: varyans", TX("F_Ceyrek1|D\u00D6RTTEB\u0130RL\u0130K: birinci \u00E7eyrek"), TX("F_Ceyrek3|D\u00D6RTTEB\u0130RL\u0130K: \u00FC\u00E7\u00FCnc\u00FC \u00E7eyrek"), TX("G_Analiz|Enflasyon, ciro ve b\u00FCt\u00E7e analizi"), "G_KupPanel|Filtre panelini kur veya yenile", TX("G_KupUygula|Filtreleri uygula ve g\u00FCncelle"), TX("G_KupDegerler|Se\u00E7ili alan\u0131n de\u011Ferlerini getir"), TX("G_ArsYil|Y\u0131l\u0131 ar\u015Fivle"), TX("G_ArsRapor|Ar\u015Fiv raporu"), TX("G_ArsAnaliz|Ar\u015Fiv analizi"), TX("G_ArsKlasor|Ar\u015Fiv klas\u00F6r\u00FC"), TX("G_ArsDemo|Ar\u015Fiv demosu"))
End Function


Public Function PairsFormula(ByVal ref As String, ByVal rule As String, ByVal other As String) As String
    Dim p As Variant, i As Long, kv As Variant, f As String, closers As String
    p = Split(rule, ";")
    For i = 0 To UBound(p)
        kv = Split(CStr(p(i)), ":")
        If UBound(kv) <> 1 Then Exit Function
        f = f & "IF(" & ref & "=" & Lit(Trim$(CStr(kv(0)))) & "," & Lit(Trim$(CStr(kv(1)))) & ","
        closers = closers & ")"
    Next i
    PairsFormula = "=" & f & Lit(other) & closers
End Function

Public Sub F_Bul()
    BeginStep "F_Bul"
    Do_F_Bul
    EndStep
End Sub


Private Sub Do_F_Bul()
    Dim a As String
    If Not AskText(LX("Aranan metin?"), " ", a) Then Exit Sub
    ColumnFormula "FIND(" & QuoteText(a) & ",{x})", "{h} konum", "0"
End Sub

Public Sub F_Oncesi()
    BeginStep "F_Oncesi"
    Do_F_Oncesi
    EndStep
End Sub

Private Sub Do_F_Oncesi()
    Dim a As String
    If Not AskText(LX(TX("\u0130\u015Faret?")), "-", a) Then Exit Sub
    ColumnFormula "IFERROR(LEFT({x},FIND(" & QuoteText(a) & ",{x})-1),"""")", TX("{h} \u00F6ncesi"), ""
End Sub

Public Sub F_Sonrasi()
    BeginStep "F_Sonrasi"
    Do_F_Sonrasi
    EndStep
End Sub

Private Sub Do_F_Sonrasi()
    Dim a As String
    If Not AskText(LX(TX("\u0130\u015Faret?")), "-", a) Then Exit Sub
    ColumnFormula "IFERROR(MID({x},FIND(" & QuoteText(a) & ",{x})+" & Len(a) & ",LEN({x})),"""")", TX("{h} sonras\u0131"), ""
End Sub

Public Sub F_IlkKelime()
    BeginStep "F_IlkKelime"
    Do_F_IlkKelime
    EndStep
End Sub

Private Sub Do_F_IlkKelime()
    ColumnFormula "IFERROR(LEFT(TRIM({x}),FIND("" "",TRIM({x}))-1),TRIM({x}))", "{h} ilk kelime", ""
End Sub

Public Sub F_SonKelime()
    BeginStep "F_SonKelime"
    Do_F_SonKelime
    EndStep
End Sub

Private Sub Do_F_SonKelime()
    ColumnFormula "TRIM(RIGHT(SUBSTITUTE(TRIM({x}),"" "",REPT("" "",255)),255))", "{h} son kelime", ""
End Sub

Public Sub F_KelimeSay()
    BeginStep "F_KelimeSay"
    Do_F_KelimeSay
    EndStep
End Sub

Private Sub Do_F_KelimeSay()
    ColumnFormula "IF(TRIM({x})="""",0,LEN(TRIM({x}))-LEN(SUBSTITUTE(TRIM({x}),"" "",""""))+1)", TX("{h} kelime say\u0131s\u0131"), "0"
End Sub

Public Sub F_BosMu()
    BeginStep "F_BosMu"
    Do_F_BosMu
    EndStep
End Sub

Private Sub Do_F_BosMu()
    ColumnFormula TX("IF({x}="""",""Bo\u015F"",""Dolu"")"), TX("{h} bo\u015F mu"), ""
End Sub

Public Sub F_SayiMi()
    BeginStep "F_SayiMi"
    Do_F_SayiMi
    EndStep
End Sub

Private Sub Do_F_SayiMi()
    ColumnFormula TX("IF(ISNUMBER({x}),""Say\u0131"",""De\u011Fil"")"), TX("{h} say\u0131 m\u0131"), ""
End Sub

Public Sub F_Arada()
    BeginStep "F_Arada"
    Do_F_Arada
    EndStep
End Sub

Private Sub Do_F_Arada()
    Dim a As String, b As String, la As String, lb As String
    If Not AskText(LX("En az?"), "0", a) Then Exit Sub
    If Not AskText(LX(TX("En \u00E7ok?")), "100", b) Then Exit Sub
    la = NumberLiteral(a)
    lb = NumberLiteral(b)
    If Len(la) = 0 Or Len(lb) = 0 Then
        Say LX(TX("Say\u0131 yaz."))
        Exit Sub
    End If
    ColumnFormula "IF(AND({x}>=" & la & ",{x}<=" & lb & TX("),""Evet"",""Hay\u0131r"")"), TX("{h} aral\u0131kta m\u0131"), ""
End Sub

Public Sub F_Esle()
    BeginStep "F_Esle"
    Do_F_Esle
    EndStep
End Sub

Private Sub Do_F_Esle()
    Dim rule As String, other As String, f As String, t As TableCtx, col As Long, target As Object, h As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    If Not AskText(LX(TX("Kural: de\u011Fer:sonu\u00E7 bi\u00E7iminde")) & vbCrLf & LX(TX("\u00D6rnek: Ege:Bat\u0131;Marmara:Kuzey")), "", rule) Then Exit Sub
    If Not AskText(LX(TX("Listede olmayanlara ne yaz\u0131ls\u0131n?")), LX(TX("Di\u011Fer")), other) Then Exit Sub
    f = PairsFormula(RowRef(t, col), rule, other)
    If Len(f) = 0 Then
        Say LX(TX("Kural anla\u015F\u0131lamad\u0131. \u00D6rnek: Ege:Bat\u0131;Marmara:Kuzey"))
        Exit Sub
    End If
    h = HeaderOf(t, col) & LX(TX(" e\u015Flenmi\u015F"))
    Finish NewColumn(t, h, f, "", target), h
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_IkiSutun()
    BeginStep "F_IkiSutun"
    Do_F_IkiSutun
    EndStep
End Sub

Private Sub Do_F_IkiSutun()
    Dim t As TableCtx, c1 As Long, c2 As Long, op As String, target As Object, h As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c1 = Application.ActiveCell.Column
    If Not AskText(LX(TX("\u0130\u015Flem? + - * /")), "*", op) Then Exit Sub
    op = Trim$(op)
    If Len(op) <> 1 Or InStr("+-*/", op) = 0 Then
        Say LX(TX("\u0130\u015Flem + - * / olmal\u0131."))
        Exit Sub
    End If
    If Not PickSameSheet(t, LX(TX("\u0130kinci s\u00FCtundan bir h\u00FCcre se\u00E7.")), c2) Then Exit Sub
    h = HeaderOf(t, c1) & " " & op & " " & HeaderOf(t, c2)
    Finish NewColumn(t, h, "=" & RowRef(t, c1) & op & RowRef(t, c2), "", target), h
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_SatirHesap()
    BeginStep "F_SatirHesap"
    Do_F_SatirHesap
    EndStep
End Sub

Private Sub Do_F_SatirHesap()
    Dim t As TableCtx, c1 As Long, c2 As Long, c3 As Long, a As String, fn As String, h As String, refs As String, target As Object
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c1 = Application.ActiveCell.Column
    If Not AskText(LX(TX("Hesap? 1 = Topla, 2 = Ortalama, 3 = En b\u00FCy\u00FCk, 4 = En k\u00FC\u00E7\u00FCk")), "1", a) Then Exit Sub
    Select Case Trim$(a)
        Case "2": fn = "AVERAGE": h = LX(TX("Sat\u0131r ortalamas\u0131"))
        Case "3": fn = "MAX": h = LX(TX("Sat\u0131r en b\u00FCy\u00FC\u011F\u00FC"))
        Case "4": fn = "MIN": h = LX(TX("Sat\u0131r en k\u00FC\u00E7\u00FC\u011F\u00FC"))
        Case Else: fn = "SUM": h = LX(TX("Sat\u0131r toplam\u0131"))
    End Select
    If Not PickSameSheet(t, LX(TX("\u0130kinci s\u00FCtundan bir h\u00FCcre se\u00E7.")), c2) Then Exit Sub
    refs = RowRef(t, c1) & "," & RowRef(t, c2)
    If AskYes(LX(TX("\u00DC\u00E7\u00FCnc\u00FC s\u00FCtun da eklensin mi?"))) Then
        If Not PickSameSheet(t, LX(TX("\u00DC\u00E7\u00FCnc\u00FC s\u00FCtundan bir h\u00FCcre se\u00E7.")), c3) Then Exit Sub
        refs = refs & "," & RowRef(t, c3)
    End If
    Finish NewColumn(t, h, "=" & fn & "(" & refs & ")", "", target), h
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_Karekok()
    BeginStep "F_Karekok"
    Do_F_Karekok
    EndStep
End Sub

Private Sub Do_F_Karekok()
    ColumnFormula "SQRT({x})", TX("{h} karek\u00F6k"), ""
End Sub

Public Sub F_Kuvvet()
    BeginStep "F_Kuvvet"
    Do_F_Kuvvet
    EndStep
End Sub

Private Sub Do_F_Kuvvet()
    ColumnWithNumber "POWER({x},{n})", LX(TX("\u00DCs?")), "2", TX("{h} \u00FCss\u00FC {n}")
End Sub

Public Sub F_Tavan()
    BeginStep "F_Tavan"
    Do_F_Tavan
    EndStep
End Sub

Private Sub Do_F_Tavan()
    ColumnWithNumber "CEILING({x},{n})", LX(TX("Hangi kat\u0131na?")), "10", "{h} (tavan)"
End Sub

Public Sub F_Taban()
    BeginStep "F_Taban"
    Do_F_Taban
    EndStep
End Sub

Private Sub Do_F_Taban()
    ColumnWithNumber "FLOOR({x},{n})", LX(TX("Hangi kat\u0131na?")), "10", "{h} (taban)"
End Sub

Public Sub F_AyAdi()
    BeginStep "F_AyAdi"
    Do_F_AyAdi
    EndStep
End Sub

Private Sub Do_F_AyAdi()
    If OtoEN() Then
        ColumnFormula "CHOOSE(MONTH({x}),""January"",""February"",""March"",""April"",""May"",""June"",""July"",""August"",""September"",""October"",""November"",""December"")", "{h} month name", ""
    Else
        ColumnFormula TX("CHOOSE(MONTH({x}),""Ocak"",""\u015Eubat"",""Mart"",""Nisan"",""May\u0131s"",""Haziran"",""Temmuz"",""A\u011Fustos"",""Eyl\u00FCl"",""Ekim"",""Kas\u0131m"",""Aral\u0131k"")"), TX("{h} ay ad\u0131"), ""
    End If
End Sub

Public Sub F_GunAdi()
    BeginStep "F_GunAdi"
    Do_F_GunAdi
    EndStep
End Sub

Private Sub Do_F_GunAdi()
    ColumnFormula TX("CHOOSE(WEEKDAY({x},2),""Pazartesi"",""Sal\u0131"",""\u00C7ar\u015Famba"",""Per\u015Fembe"",""Cuma"",""Cumartesi"",""Pazar"")"), TX("{h} g\u00FCn ad\u0131"), ""
End Sub

Public Sub F_YilAy()
    BeginStep "F_YilAy"
    Do_F_YilAy
    EndStep
End Sub

Private Sub Do_F_YilAy()
    ColumnFormula "YEAR({x})&""-""&RIGHT(""0""&MONTH({x}),2)", TX("{h} y\u0131l-ay"), ""
End Sub

Public Sub F_IsGunuEkle()
    BeginStep "F_IsGunuEkle"
    Do_F_IsGunuEkle
    EndStep
End Sub

Private Sub Do_F_IsGunuEkle()
    ColumnWithNumber "WORKDAY({x},{n})", LX(TX("Ka\u00E7 i\u015F g\u00FCn\u00FC?")), "5", TX("{h} +{n} i\u015F g\u00FCn\u00FC")
End Sub

Public Sub F_TarihYap()
    BeginStep "F_TarihYap"
    Do_F_TarihYap
    EndStep
End Sub

Private Sub Do_F_TarihYap()
    Dim t As TableCtx, c1 As Long, c2 As Long, c3 As Long, target As Object
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c1 = Application.ActiveCell.Column
    If Not PickSameSheet(t, HeaderOf(t, c1) & LX(TX(" y\u0131l kabul edildi. Ay s\u00FCtunundan bir h\u00FCcre se\u00E7.")), c2) Then Exit Sub
    If Not PickSameSheet(t, LX(TX("G\u00FCn s\u00FCtunundan bir h\u00FCcre se\u00E7.")), c3) Then Exit Sub
    Finish NewColumn(t, LX("Tarih"), "=DATE(" & RowRef(t, c1) & "," & RowRef(t, c2) & "," & RowRef(t, c3) & ")", "dd.mm.yyyy", target), LX("Tarih")
    Exit Sub
Fail:
    Oops
End Sub

Public Sub F_Yas()
    BeginStep "F_Yas"
    Do_F_Yas
    EndStep
End Sub

Private Sub Do_F_Yas()
    ColumnFormula "DATEDIF({x},TODAY(),""y"")", TX("{h} y\u0131l"), "0"
End Sub

Private Sub ColumnWithLiteral(ByVal tpl As String, ByVal prompt As String, ByVal def As String, ByVal headerFmt As String)
    Dim n As String, L As String
    If Not AskText(prompt, def, n) Then Exit Sub
    L = NumberLiteral(n)
    If Len(L) = 0 Then
        Say LX(TX("Say\u0131 yaz."))
        Exit Sub
    End If
    ColumnFormula Replace(tpl, "{n}", L), headerFmt, ""
End Sub

Public Sub F_Kur()
    BeginStep "F_Kur"
    Do_F_Kur
    EndStep
End Sub

Private Sub Do_F_Kur()
    ColumnWithLiteral "{x}*{n}", LX("Kur?"), "32,5", TX("{h} (\u00E7evrilmi\u015F)")
End Sub

Public Sub F_KdvDahil()
    BeginStep "F_KdvDahil"
    Do_F_KdvDahil
    EndStep
End Sub

Private Sub Do_F_KdvDahil()
    ColumnWithLiteral "{x}*(1+{n}/100)", LX(TX("KDV y\u00FCzdesi?")), "20", "{h} KDV dahil"
End Sub

Public Sub F_KdvHaric()
    BeginStep "F_KdvHaric"
    Do_F_KdvHaric
    EndStep
End Sub

Private Sub Do_F_KdvHaric()
    ColumnWithLiteral "{x}/(1+{n}/100)", LX(TX("KDV y\u00FCzdesi?")), "20", TX("{h} KDV hari\u00E7")
End Sub

Public Sub F_Taksit()
    BeginStep "F_Taksit"
    Do_F_Taksit
    EndStep
End Sub

Private Sub Do_F_Taksit()
    Dim r As String, n As String, lr As String
    If Not AskText(LX(TX("Ayl\u0131k faiz y\u00FCzdesi?")), "3", r) Then Exit Sub
    If Not AskText(LX(TX("Ka\u00E7 ay?")), "12", n) Then Exit Sub
    lr = NumberLiteral(r)
    If Len(lr) = 0 Or Not IsDigitsOnly(n) Or Len(n) = 0 Then
        Say LX(TX("Faiz ve ay say\u0131 olmal\u0131."))
        Exit Sub
    End If
    ColumnFormula "PMT(" & lr & "/100," & n & ",-{x})", "{h} taksit", "#,##0.00"
End Sub

Public Sub F_EnCok()
    BeginStep "F_EnCok"
    Do_F_EnCok
    EndStep
End Sub

Private Sub Do_F_EnCok()
    SummaryRow "MODE", LX(TX("En \u00E7ok tekrar eden"))
End Sub

Public Sub F_Varyans()
    BeginStep "F_Varyans"
    Do_F_Varyans
    EndStep
End Sub

Private Sub Do_F_Varyans()
    SummaryRow "VAR", LX("Varyans")
End Sub

Public Sub F_Ceyrek1()
    BeginStep "F_Ceyrek1"
    Do_F_Ceyrek1
    EndStep
End Sub

Private Sub Do_F_Ceyrek1()
    QuartileRow 1, LX(TX("1. \u00E7eyrek"))
End Sub

Public Sub F_Ceyrek3()
    BeginStep "F_Ceyrek3"
    Do_F_Ceyrek3
    EndStep
End Sub

Private Sub Do_F_Ceyrek3()
    QuartileRow 3, LX(TX("3. \u00E7eyrek"))
End Sub

Private Sub QuartileRow(ByVal q As Long, ByVal label As String)
    Dim t As TableCtx, c As Long, rowN As Long, L As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c = Application.ActiveCell.Column
    rowN = t.lastRow + 1
    If Len(CStr(t.ws.Cells(rowN, c).Formula)) > 0 Then
        Say LX(TX("Tablonun hemen alt\u0131ndaki h\u00FCcre dolu."))
        Exit Sub
    End If
    SaveUndo t.ws.Cells(rowN, c)
    L = ColLetters(c)
    t.ws.Cells(rowN, c).Formula = "=QUARTILE(" & L & t.firstRow & ":" & L & t.lastRow & "," & q & ")"
    t.ws.Cells(rowN, c).Font.Bold = True
    If Len(CStr(t.ws.Cells(rowN, t.firstCol).Formula)) = 0 Then t.ws.Cells(rowN, t.firstCol).Value = "'" & label
    Exit Sub
Fail:
    Oops
End Sub


' ---------- Analiz: enflasyonlu gecen yil, Gider/Ciro, butce ----------

Public Function MonthOfValue(ByVal v As Variant) As Long
    Dim s As String, names As Variant, i As Long
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDouble Or VarType(v) = vbLong Or VarType(v) = vbInteger Or VarType(v) = vbCurrency Then
        If v >= 1 And v <= 12 And v = Int(v) Then MonthOfValue = CLng(v)
        Exit Function
    End If
    s = FoldTr(CStr(v))
    If IsDigitsOnly(s) And Len(s) > 0 And Len(s) <= 2 Then
        If CLng(s) >= 1 And CLng(s) <= 12 Then MonthOfValue = CLng(s)
        Exit Function
    End If
    names = Array("ocak", "subat", "mart", "nisan", "mayis", "haziran", "temmuz", "agustos", "eylul", "ekim", "kasim", "aralik")
    For i = 0 To 11
        If s = names(i) Or (Len(s) = 3 And s = Left$(names(i), 3)) Then
            MonthOfValue = i + 1
            Exit Function
        End If
    Next i
End Function


Private Function RowPeriod(ByVal d As Variant, ByVal yv As Variant, ByVal useYear As Boolean, ByRef y As Long, ByRef m As Long) As Boolean
    Dim p As Variant
    If useYear Then
        If IsError(yv) Or IsEmpty(yv) Then Exit Function
        If Not IsNumeric(yv) Then Exit Function
        y = CLng(yv)
        m = MonthOfValue(d)
        RowPeriod = (y > 1900 And m > 0)
        Exit Function
    End If
    If IsError(d) Or IsEmpty(d) Then Exit Function
    If VarType(d) = vbString Then
        p = ParseDateText(CStr(d), "dmy")
        If IsEmpty(p) Then Exit Function
        d = p
    End If
    If Not IsNumeric(CDbl(d)) Then Exit Function
    If CDbl(d) < 1 Then Exit Function
    y = Year(CDate(CDbl(d)))
    m = Month(CDate(CDbl(d)))
    RowPeriod = True
End Function


' 1-12: gecen yil, 13-24: bu yil. Y = 0 ise yalniz en buyuk yili bulur
Private Function ReadMonthly(ByVal valC As Object, ByVal dateC As Object, ByVal yearC As Object, ByVal fC As Object, ByVal fVals As String, ByVal YY As Long, ByRef sumA() As Double, ByRef cntA() As Long) As Long
    Dim ws As Object, r1 As Long, r2 As Long, va As Variant, da As Variant, ya As Variant, fa As Variant, r As Long, y As Long, m As Long, idx As Long, v As Variant, maxY As Long, yv As Variant, ok As Boolean
    ReDim sumA(1 To 24)
    ReDim cntA(1 To 24)
    Set ws = valC.Worksheet
    DataRows valC, r1, r2
    va = ColumnArray(ws.Range(ws.Cells(r1, valC.Column), ws.Cells(r2, valC.Column)))
    da = ColumnArray(ws.Range(ws.Cells(r1, dateC.Column), ws.Cells(r2, dateC.Column)))
    If Not yearC Is Nothing Then ya = ColumnArray(ws.Range(ws.Cells(r1, yearC.Column), ws.Cells(r2, yearC.Column)))
    If Not fC Is Nothing Then fa = ColumnArray(ws.Range(ws.Cells(r1, fC.Column), ws.Cells(r2, fC.Column)))
    For r = 1 To UBound(va, 1)
        ok = True
        If Not fC Is Nothing Then
            If IsError(fa(r, 1)) Then
                ok = False
            Else
                ok = ListHas(fVals, CStr(fa(r, 1)))
            End If
        End If
        If ok Then
            If yearC Is Nothing Then yv = Empty Else yv = ya(r, 1)
            If RowPeriod(da(r, 1), yv, Not yearC Is Nothing, y, m) Then
                v = va(r, 1)
                If Not IsError(v) Then
                    If VarType(v) = vbDouble Or VarType(v) = vbCurrency Or VarType(v) = vbLong Or VarType(v) = vbInteger Then
                        If y > maxY Then maxY = y
                        If y = YY Then
                            idx = 12 + m
                        ElseIf y = YY - 1 Then
                            idx = m
                        Else
                            idx = 0
                        End If
                        If idx > 0 Then
                            sumA(idx) = sumA(idx) + CDbl(v)
                            cntA(idx) = cntA(idx) + 1
                        End If
                    End If
                End If
            End If
        End If
    Next r
    ReadMonthly = maxY
End Function


Private Function PickSource(ByVal label As String, ByRef valC As Object, ByRef dateC As Object, ByRef yearC As Object, ByRef fC As Object, ByRef fVals As String) As Boolean
    Set valC = Nothing
    Set dateC = Nothing
    Set yearC = Nothing
    Set fC = Nothing
    fVals = ""
    Set valC = AskCellUI(label & LX(TX(": tutar s\u00FCtunundan bir h\u00FCcre se\u00E7. Ba\u015Fka a\u00E7\u0131k dosya da olabilir.")))
    If valC Is Nothing Then Exit Function
    If AskYesUI(label & LX(TX(": tarih tek s\u00FCtunda m\u0131?")) & vbCrLf & LX(TX("Evet: tarih s\u00FCtunu. Hay\u0131r: y\u0131l ve ay ayr\u0131 s\u00FCtunlarda."))) Then
        Set dateC = AskCellUI(label & LX(TX(": tarih s\u00FCtunundan bir h\u00FCcre se\u00E7.")))
        If dateC Is Nothing Then Exit Function
    Else
        Set yearC = AskCellUI(label & LX(TX(": y\u0131l s\u00FCtunundan bir h\u00FCcre se\u00E7.")))
        If yearC Is Nothing Then Exit Function
        Set dateC = AskCellUI(label & LX(TX(": ay s\u00FCtunundan bir h\u00FCcre se\u00E7.")))
        If dateC Is Nothing Then Exit Function
    End If
    If AskYesUI(label & LX(TX(": yaln\u0131z belirli sat\u0131rlar m\u0131 al\u0131ns\u0131n? \u00D6rnek: T\u00FCr s\u00FCtununda Opex."))) Then
        Set fC = AskCellUI(label & LX(TX(": s\u00FCz\u00FClecek s\u00FCtundan bir h\u00FCcre se\u00E7.")))
        If fC Is Nothing Then Exit Function
        If Not AskTextUI(LX(TX("Hangi de\u011Ferler? Birden \u00E7oksa ; ile ay\u0131r.")), "", fVals) Then Exit Function
    End If
    PickSource = True
End Function


Public Function InfDivisor(ByRef vals() As Double, ByRef cnt() As Long, ByVal kind As Long, ByVal scaleNo As Long) As Double
    ' scaleNo: 1 otomatik, 2 yuzde, 3 oran
    Dim tmp() As Double, n As Long, i As Long, j As Long, x As Double
    InfDivisor = 100
    If scaleNo = 3 Then InfDivisor = 1
    If scaleNo <> 1 Or kind = 1 Then Exit Function
    ReDim tmp(1 To 24)
    For i = 1 To 24
        If cnt(i) > 0 Then
            x = Abs(vals(i) / cnt(i))
            j = n
            Do While j >= 1
                If tmp(j) <= x Then Exit Do
                tmp(j + 1) = tmp(j)
                j = j - 1
            Loop
            tmp(j + 1) = x
            n = n + 1
        End If
    Next i
    If n = 0 Then Exit Function
    If tmp(n \ 2 + 1) < IIf(kind = 3, 0.2, 1.5) Then InfDivisor = 1
End Function


' kind: 1 endeks, 2 yillik %, 3 aylik %. Yoksa -1
Public Function FactorFor(ByRef vals() As Double, ByRef cnt() As Long, ByVal kind As Long, ByVal m As Long, ByVal div As Double) As Double
    Dim k As Long, f As Double
    FactorFor = -1
    If kind = 1 Then
        If cnt(12 + m) > 0 And cnt(m) > 0 Then
            If vals(m) <> 0 Then FactorFor = (vals(12 + m) / cnt(12 + m)) / (vals(m) / cnt(m))
        End If
    ElseIf kind = 2 Then
        If cnt(12 + m) > 0 Then FactorFor = 1 + (vals(12 + m) / cnt(12 + m)) / div
    Else
        f = 1
        For k = 1 To 12
            If cnt(m + k) = 0 Then Exit Function
            f = f * (1 + (vals(m + k) / cnt(m + k)) / div)
        Next k
        FactorFor = f
    End If
End Function


Private Function AnSum(ByVal col As String, ByVal q As Long, ByVal extra As String) As String
    Dim c As String
    c = "$" & col & "$6:$" & col & "$17"
    AnSum = "SUMIFS(" & c & "," & IIf(q > 0, "$B$6:$B$17," & q & ",", "") & "$T$6:$T$17,1" & IIf(Len(extra) > 0, ",$" & extra & "$6:$" & extra & "$17,1", "") & ")"
End Function


Private Sub AnalizRoll(ByVal ws As Object, ByVal r As Long, ByVal q As Long, ByVal label As String)
    Dim s As String
    s = CStr(r)
    ws.Cells(r, 1).Value = "'" & label
    If q > 0 Then ws.Cells(r, 2).Value = q
    ws.Range("C" & s).Formula = "=" & AnSum("C", q, "")
    ws.Range("E" & s).Formula = "=" & AnSum("E", q, "")
    ws.Range("D" & s).Formula = "=IF(" & AnSum("C", q, "X") & "=0,"""",E" & s & "/" & AnSum("C", q, "X") & ")"
    ws.Range("F" & s).Formula = "=" & AnSum("F", q, "")
    ws.Range("G" & s).Formula = "=" & AnSum("G", q, "")
    ws.Range("H" & s).Formula = "=IF(E" & s & "=0,"""",G" & s & "/E" & s & ")"
    ws.Range("I" & s).Formula = "=IF(C" & s & "=0,"""",F" & s & "/C" & s & "-1)"
    ws.Range("J" & s).Formula = "=" & AnSum("J", q, "")
    ws.Range("K" & s).Formula = "=IF(J" & s & "=0,""""," & AnSum("F", q, "U") & "/J" & s & ")"
    ws.Range("L" & s).Formula = "=" & AnSum("L", q, "")
    ws.Range("M" & s).Formula = "=IF(L" & s & "=0,""""," & AnSum("C", q, "V") & "/L" & s & ")"
    ws.Range("N" & s).Formula = "=" & AnSum("N", q, "")
    ws.Range("O" & s).Formula = "=" & AnSum("O", q, "")
    ws.Range("P" & s).Formula = "=IF(O" & s & "=0,""""," & AnSum("N", q, "W") & "/O" & s & ")"
    ws.Range("Q" & s).Formula = "=IF(OR(K" & s & "="""",P" & s & "=""""),"""",(K" & s & "-P" & s & ")*100)"
    ws.Range("R" & s).Formula = "=" & AnSum("R", q, "")
    ws.Range("S" & s).Formula = "=IF(N" & s & "=0,"""",R" & s & "/N" & s & ")"
    ws.Range("T" & s).Formula = "=COUNTIFS(" & IIf(q > 0, "$B$6:$B$17," & q & ",", "") & "$T$6:$T$17,1)"
End Sub


Private Sub AnalizHead(ByVal ws As Object, ByVal r As Long)
    HeaderRowAt ws, r, 1, Array(TX("D\u00F6nem"), LX(TX("\u00C7eyrek")), LX(TX("Ge\u00E7en y\u0131l")), LX(TX("Enf. \u00E7arpan\u0131")), LX(TX("Enflasyonlu ge\u00E7en y\u0131l")), LX(TX("Bu y\u0131l")), LX(TX("\u0130yile\u015Fme tutar\u0131")), TX("\u0130yile\u015Fme oran\u0131"), LX(TX("Nominal de\u011Fi\u015Fim")), "Ciro", "Gider/Ciro", LX(TX("Ge\u00E7en y\u0131l ciro")), LX(TX("Ge\u00E7en y\u0131l Gider/Ciro")), TX("B\u00FCt\u00E7e gideri"), TX("B\u00FCt\u00E7e cirosu"), LX(TX("B\u00FCt\u00E7e Gider/Ciro")), LX(TX("B\u00FCt\u00E7eye fark (puan)")), LX(TX("B\u00FCt\u00E7e sapmas\u0131")), LX("Sapma %"), LX("Kapanan ay"), LX("Ciro var"), "GY ciro var", LX(TX("B\u00FCt\u00E7e ciro var")), LX("Enf var"))
End Sub


Public Sub G_Analiz()
    Dim cV As Object, cD As Object, cY As Object, cF As Object, fv As String, a() As Double, an() As Long, p() As Double, pn() As Long, inf() As Double, infN() As Long, rv() As Double, rn() As Long, bc() As Double, bn() As Long, br() As Double, brn() As Long
    Dim YY As Long, ans As String, kind As Long, scaleNo As Long, div As Double, fixedRate As Double, hasRev As Boolean, hasB As Boolean, hasBR As Boolean, hasInf As Boolean, m As Long, r As Long, s As String, ws As Object, f As Double, maxY As Long, nm As Variant, L As String, cols As Variant, i As Long
    Dim pV As Object, pD As Object, pY As Object, pF As Object, pf0 As String, sameP As Boolean
    On Error GoTo Fail
    If Not PickSource(TX("Ger\u00E7ekle\u015Fen (maliyet)"), cV, cD, cY, cF, fv) Then Exit Sub
    maxY = ReadMonthly(cV, cD, cY, cF, fv, 0, a, an)
    If maxY = 0 Then
        Say LX(TX("Se\u00E7ilen s\u00FCtunlardan tarih ve tutar okunamad\u0131."))
        Exit Sub
    End If
    If Not AskTextUI(TX("Hangi y\u0131l analiz edilsin?"), CStr(maxY), ans) Then Exit Sub
    If Not IsDigitsOnly(Trim$(ans)) Or Len(Trim$(ans)) <> 4 Then Exit Sub
    YY = CLng(Trim$(ans))
    ReadMonthly cV, cD, cY, cF, fv, YY, a, an
    sameP = True
    If AskYesUI((YY - 1) & LX(TX(" ger\u00E7ekle\u015Feni ba\u015Fka bir tabloda m\u0131?"))) Then
        sameP = False
        If Not PickSource((YY - 1) & TX(" ger\u00E7ekle\u015Feni"), pV, pD, pY, pF, pf0) Then Exit Sub
        ReadMonthly pV, pD, pY, pF, pf0, YY, p, pn
    End If
    ' Enflasyon
    If Not AskTextUI(LX(TX("Enflasyon nas\u0131l verili?")) & vbCrLf & LX("1 = Endeks") & vbCrLf & LX(TX("2 = Y\u0131ll\u0131k % de\u011Fi\u015Fim")) & vbCrLf & LX(TX("3 = Ayl\u0131k % de\u011Fi\u015Fim")) & vbCrLf & LX(TX("4 = Tek oran yazaca\u011F\u0131m")), "1", ans) Then Exit Sub
    kind = AnswerNo(ans, 4, 1)
    If kind = 4 Then
        If Not AskTextUI(LX(TX("Y\u0131ll\u0131k enflasyon y\u00FCzdesi?")), "50", ans) Then Exit Sub
        If Len(NumberLiteral(ans)) = 0 Then
            Say LX(TX("Say\u0131 yaz."))
            Exit Sub
        End If
        fixedRate = Val(NumberLiteral(ans))
    Else
        If Not PickSource("Enflasyon", cV, cD, cY, cF, fv) Then Exit Sub
        ReadMonthly cV, cD, cY, cF, fv, YY, inf, infN
        scaleNo = 1
        If kind <> 1 Then
            If Not AskTextUI(LX(TX("De\u011Ferlerin bi\u00E7imi?")) & vbCrLf & LX("1 = Otomatik anla") & vbCrLf & LX("2 = 65 demek %65") & vbCrLf & LX("3 = 0,65 demek %65"), "1", ans) Then Exit Sub
            scaleNo = AnswerNo(ans, 3, 1)
        End If
        div = InfDivisor(inf, infN, kind, scaleNo)
    End If
    If AskYesUI(LX(TX("Ciro verisi eklensin mi? (Gider/Ciro oran\u0131 i\u00E7in)"))) Then
        If Not PickSource("Ciro", cV, cD, cY, cF, fv) Then Exit Sub
        ReadMonthly cV, cD, cY, cF, fv, YY, rv, rn
        hasRev = True
    End If
    If AskYesUI(LX(TX("B\u00FCt\u00E7e gideri eklensin mi?"))) Then
        If Not PickSource(TX("B\u00FCt\u00E7e gideri"), cV, cD, cY, cF, fv) Then Exit Sub
        ReadMonthly cV, cD, cY, cF, fv, YY, bc, bn
        hasB = True
        If AskYesUI(LX(TX("B\u00FCt\u00E7e cirosu eklensin mi? (B\u00FCt\u00E7e Gider/Ciro i\u00E7in)"))) Then
            If Not PickSource(TX("B\u00FCt\u00E7e cirosu"), cV, cD, cY, cF, fv) Then Exit Sub
            ReadMonthly cV, cD, cY, cF, fv, YY, br, brn
            hasBR = True
        End If
    End If
    Application.ScreenUpdating = False
    Set ws = NewReport(LX("Analiz"))
    ws.Range("A1").Value = LX("Analiz ") & YY
    ws.Range("A2").Value = LX(TX("\u0130yile\u015Fme oran\u0131 = (enflasyonlu ge\u00E7en y\u0131l - bu y\u0131l) / enflasyonlu ge\u00E7en y\u0131l. Girdiler de\u011Fer, hesaplar form\u00FCld\u00FCr. \u00C7eyrek ve y\u0131lda yaln\u0131z ger\u00E7ekle\u015Feni olan aylar k\u0131yaslan\u0131r."))
    AnalizHead ws, 5
    nm = LxMonths()
    For m = 1 To 12
        r = 5 + m
        s = CStr(r)
        ws.Cells(r, 1).Value = "'" & nm(m - 1)
        ws.Cells(r, 2).Value = (m + 2) \ 3
        If sameP Then
            If an(m) > 0 Then ws.Range("C" & s).Value = a(m)
        Else
            If pn(m) > 0 Then ws.Range("C" & s).Value = p(m)
        End If
        If kind = 4 Then
            f = 1 + fixedRate / 100
        Else
            f = FactorFor(inf, infN, kind, m, div)
        End If
        If f > 0 Then ws.Range("D" & s).Value = f
        If an(12 + m) > 0 Then ws.Range("F" & s).Value = a(12 + m)
        If hasRev Then
            If rn(12 + m) > 0 Then ws.Range("J" & s).Value = rv(12 + m)
            If rn(m) > 0 Then ws.Range("L" & s).Value = rv(m)
        End If
        If hasB Then
            If bn(12 + m) > 0 Then ws.Range("N" & s).Value = bc(12 + m)
        End If
        If hasBR Then
            If brn(12 + m) > 0 Then ws.Range("O" & s).Value = br(12 + m)
        End If
        ws.Range("E" & s).Formula = "=IF(OR(C" & s & "="""",D" & s & "=""""),"""",C" & s & "*D" & s & ")"
        ws.Range("G" & s).Formula = "=IF(OR(E" & s & "="""",F" & s & "=""""),"""",E" & s & "-F" & s & ")"
        ws.Range("H" & s).Formula = "=IF(G" & s & "="""","""",IF(E" & s & "=0,"""",G" & s & "/E" & s & "))"
        ws.Range("I" & s).Formula = "=IF(OR(C" & s & "="""",F" & s & "=""""),"""",IF(C" & s & "=0,"""",F" & s & "/C" & s & "-1))"
        ws.Range("K" & s).Formula = "=IF(OR(F" & s & "="""",J" & s & "=""""),"""",IF(J" & s & "=0,"""",F" & s & "/J" & s & "))"
        ws.Range("M" & s).Formula = "=IF(OR(C" & s & "="""",L" & s & "=""""),"""",IF(L" & s & "=0,"""",C" & s & "/L" & s & "))"
        ws.Range("P" & s).Formula = "=IF(OR(N" & s & "="""",O" & s & "=""""),"""",IF(O" & s & "=0,"""",N" & s & "/O" & s & "))"
        ws.Range("Q" & s).Formula = "=IF(OR(K" & s & "="""",P" & s & "=""""),"""",(K" & s & "-P" & s & ")*100)"
        ws.Range("R" & s).Formula = "=IF(OR(F" & s & "="""",N" & s & "=""""),"""",F" & s & "-N" & s & ")"
        ws.Range("S" & s).Formula = "=IF(R" & s & "="""","""",IF(N" & s & "=0,"""",R" & s & "/N" & s & "))"
        ws.Range("T" & s).Formula = "=IF(ISNUMBER(F" & s & "),1,0)"
        ws.Range("U" & s).Formula = "=IF(ISNUMBER(J" & s & "),1,0)"
        ws.Range("V" & s).Formula = "=IF(ISNUMBER(L" & s & "),1,0)"
        ws.Range("W" & s).Formula = "=IF(ISNUMBER(O" & s & "),1,0)"
        ws.Range("X" & s).Formula = "=IF(ISNUMBER(E" & s & "),1,0)"
    Next m
    ws.Range("A20").Value = LX(TX("\u00C7eyreklik (yaln\u0131z kapanan aylar)"))
    AnalizHead ws, 21
    For i = 1 To 4
        AnalizRoll ws, 21 + i, i, i & LX(TX(". \u00E7eyrek"))
    Next i
    ws.Range("A27").Value = LX(TX("Y\u0131ll\u0131k (yaln\u0131z kapanan aylar)"))
    AnalizHead ws, 28
    AnalizRoll ws, 29, 0, CStr(YY)
    AnalizFormat ws, hasRev, hasB, hasBR
    AnalizCharts ws, YY, hasRev, hasBR
    Application.ScreenUpdating = True
    ws.Activate
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub


Private Sub AnalizFormat(ByVal ws As Object, ByVal hasRev As Boolean, ByVal hasB As Boolean, ByVal hasBR As Boolean)
    Dim blocks As Variant, b As Long, r1 As Long, r2 As Long, col As Variant, i As Long
    On Error Resume Next
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").Font.Bold = True
    ws.Range("A20").Font.Bold = True
    ws.Range("A27").Font.Bold = True
    blocks = Array(6, 17, 22, 25, 29, 29)
    For b = 0 To 4 Step 2
        r1 = blocks(b)
        r2 = blocks(b + 1)
        col = Array("C", "E", "F", "G", "J", "L", "N", "O", "R")
        For i = 0 To UBound(col)
            ws.Range(col(i) & r1 & ":" & col(i) & r2).NumberFormat = "#,##0"
        Next i
        col = Array("H", "I", "K", "M", "P", "S")
        For i = 0 To UBound(col)
            ws.Range(col(i) & r1 & ":" & col(i) & r2).NumberFormat = "0.0%"
        Next i
        ws.Range("D" & r1 & ":D" & r2).NumberFormat = "0.0000"
        ws.Range("Q" & r1 & ":Q" & r2).NumberFormat = "0.00"
    Next b
    ws.Columns(1).ColumnWidth = 22
    ws.Range("C:T").ColumnWidth = 13
    ws.Columns("B").Hidden = True
    ws.Range("U:X").EntireColumn.Hidden = True
    If Not hasRev Then ws.Range("J:M").EntireColumn.Hidden = True
    If Not hasB Then
        ws.Columns("N").Hidden = True
        ws.Range("R:S").EntireColumn.Hidden = True
    End If
    If Not hasBR Then ws.Range("O:Q").EntireColumn.Hidden = True
    Application.ActiveWindow.DisplayGridlines = False
    On Error GoTo 0
End Sub


Private Sub AnalizCharts(ByVal ws As Object, ByVal YY As Long, ByVal hasRev As Boolean, ByVal hasBR As Boolean)
    Dim co As Object, ch As Object, se As Object, x As Double, y As Double
    On Error Resume Next
    y = ws.Range("A32").Top
    x = 10
    Set co = ws.ChartObjects.Add(x, y, 460, 240)
    Set ch = co.Chart
    ch.ChartType = 51
    Set se = ch.SeriesCollection.NewSeries
    se.Name = "Enflasyonlu " & (YY - 1)
    se.Values = ws.Range("E6:E17")
    se.XValues = ws.Range("A6:A17")
    Set se = ch.SeriesCollection.NewSeries
    se.Name = CStr(YY)
    se.Values = ws.Range("F6:F17")
    ch.HasTitle = True
    ch.ChartTitle.Text = LX(TX("Enflasyonlu ge\u00E7en y\u0131l ve bu y\u0131l"))
    ch.HasLegend = True
    Set co = ws.ChartObjects.Add(x + 470, y, 460, 240)
    Set ch = co.Chart
    ch.ChartType = 51
    Set se = ch.SeriesCollection.NewSeries
    se.Name = TX("\u0130yile\u015Fme oran\u0131")
    se.Values = ws.Range("H6:H17")
    se.XValues = ws.Range("A6:A17")
    ch.HasTitle = True
    ch.ChartTitle.Text = TX("\u0130yile\u015Fme oran\u0131")
    ch.HasLegend = False
    If hasRev Then
        Set co = ws.ChartObjects.Add(x + 940, y, 460, 240)
        Set ch = co.Chart
        ch.ChartType = 65
        Set se = ch.SeriesCollection.NewSeries
        se.Name = "Gider/Ciro"
        se.Values = ws.Range("K6:K17")
        se.XValues = ws.Range("A6:A17")
        Set se = ch.SeriesCollection.NewSeries
        se.Name = CStr(YY - 1)
        se.Values = ws.Range("M6:M17")
        If hasBR Then
            Set se = ch.SeriesCollection.NewSeries
            se.Name = TX("B\u00FCt\u00E7e")
            se.Values = ws.Range("P6:P17")
        End If
        ch.HasTitle = True
        ch.ChartTitle.Text = LX(TX("Gider/Ciro oran\u0131"))
        ch.HasLegend = True
    End If
    On Error GoTo 0
End Sub


' ---------- Kup filtre paneli: alanlari listeler, yazilan filtreleri uygular, yeniler ----------
' Sutunlar: A Kup, B Alan, C Teknik ad, D Kullanim, E Mevcut deger, F Yeni deger, G Durum

Public Function KupValues(ByVal txt As String) As Variant
    Dim p As Variant, i As Long, out As String
    p = Split(txt, ";")
    For i = 0 To UBound(p)
        If Len(Trim$(CStr(p(i)))) > 0 Then out = out & IIf(Len(out) > 0, vbLf, "") & Trim$(CStr(p(i)))
    Next i
    KupValues = Split(out, vbLf)
End Function


Public Function KupIsAll(ByVal txt As String) As Boolean
    Dim f As String
    f = FoldTr(Trim$(txt))
    KupIsAll = (f = "tumu" Or f = "hepsi" Or f = "(tumu)" Or f = "all" Or f = "(all)")
End Function


Public Function KupIsTech(ByVal txt As String) As Boolean
    KupIsTech = (Left$(Trim$(txt), 1) = "[" And Right$(Trim$(txt), 1) = "]")
End Function


Private Function KupConn(ByVal pt As Object) As String
    On Error Resume Next
    KupConn = pt.PivotCache.WorkbookConnection.Name
    If Err.Number <> 0 Then KupConn = ""
    Err.Clear
    On Error GoTo 0
End Function


Private Function KupIsOlap(ByVal pt As Object) As Boolean
    On Error Resume Next
    KupIsOlap = pt.PivotCache.OLAP
    Err.Clear
    On Error GoTo 0
End Function


Private Function KupOrient(ByVal o As Long) As String
    Select Case o
        Case 1: KupOrient = LX(TX("Sat\u0131r"))
        Case 2: KupOrient = LX(TX("S\u00FCtun"))
        Case 3: KupOrient = LX("Rapor filtresi")
        Case Else: KupOrient = ""
    End Select
End Function


Private Function KupCurrent(ByVal cf As Object) As String
    Dim pf As Object, v As String, a As Variant, i As Long
    On Error Resume Next
    If cf.Orientation = 3 Then
        Set pf = cf.PivotFields(1)
        If pf.EnableMultiplePageItems Then
            a = pf.VisibleItemsList
            If IsArray(a) Then
                For i = LBound(a) To UBound(a)
                    v = v & IIf(Len(v) > 0, ";", "") & CStr(a(i))
                Next i
            End If
        Else
            v = pf.CurrentPageName
        End If
    End If
    Err.Clear
    On Error GoTo 0
    KupCurrent = v
End Function


' Baglanti basina bir kez listelenir; kullanilan alanlar once gelir
Public Sub G_KupPanel()
    Dim wb As Object, ws As Object, sh As Object, pt As Object, cf As Object, r As Long, conn As String, seen As String, keepK() As String, keepV() As String, nK As Long, last As Long, i As Long, pass As Long, key As String, nPt As Long, skip As Long, listed As String
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Set ws = FindInBook(wb.Worksheets(1), "Kup_Panel")
    If Not ws Is Nothing Then
        ' Yazilmis degerler korunur
        last = ws.Cells(ws.Rows.Count, 3).End(-4162).Row
        If last >= 6 Then
            ReDim keepK(1 To last)
            ReDim keepV(1 To last)
            For i = 6 To last
                If Len(CStr(ws.Cells(i, 6).Value)) > 0 Then
                    nK = nK + 1
                    keepK(nK) = CStr(ws.Cells(i, 1).Value) & vbTab & CStr(ws.Cells(i, 3).Value)
                    keepV(nK) = CStr(ws.Cells(i, 6).Value)
                End If
            Next i
        End If
        ws.Cells.Clear
    Else
        Set ws = wb.Worksheets.Add(Before:=wb.Worksheets(1))
        ws.Name = "Kup_Panel"
    End If
    Application.ScreenUpdating = False
    HeaderRowAt ws, 5, 1, Array(LX(TX("K\u00FCp")), LX("Alan"), LX("Teknik ad"), LX(TX("Kullan\u0131m")), LX(TX("Mevcut de\u011Fer")), LX(TX("Yeni de\u011Fer")), LX("Durum"))
    r = 5
    For Each sh In wb.Worksheets
        For Each pt In sh.PivotTables
            If KupIsOlap(pt) Then
                nPt = nPt + 1
                conn = KupConn(pt)
                If InStr(vbLf & seen, vbLf & conn & vbLf) = 0 Then
                    seen = seen & conn & vbLf
                    For pass = 1 To 2
                        For Each cf In pt.CubeFields
                            If cf.CubeFieldType = 1 Then
                                If (pass = 1) = (cf.Orientation <> 0) Then
                                    r = r + 1
                                    ws.Cells(r, 1).Value = "'" & conn
                                    ws.Cells(r, 2).Value = "'" & cf.Caption
                                    ws.Cells(r, 3).Value = "'" & cf.Name
                                    ws.Cells(r, 4).Value = "'" & KupOrient(cf.Orientation)
                                    ws.Cells(r, 5).Value = "'" & KupCurrent(cf)
                                    key = conn & vbTab & cf.Name
                                    For i = 1 To nK
                                        If keepK(i) = key Then ws.Cells(r, 6).Value = "'" & keepV(i)
                                    Next i
                                End If
                            End If
                        Next cf
                    Next pass
                End If
            Else
                skip = skip + 1
            End If
        Next pt
    Next sh
    KupPanelFormat ws, r
    Application.ScreenUpdating = True
    ws.Activate
    If nPt = 0 Then
        Say LX(TX("Bu dosyada k\u00FCp ba\u011Flant\u0131l\u0131 PivotTable bulunamad\u0131."))
    ElseIf skip > 0 Then
        Say skip & LX(TX(" PivotTable k\u00FCp ba\u011Flant\u0131l\u0131 olmad\u0131\u011F\u0131 i\u00E7in listeye girmedi."))
    End If
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub


Private Sub KupPanelFormat(ByVal ws As Object, ByVal r As Long)
    On Error Resume Next
    ws.Range("A1").Value = LX(TX("K\u00FCp filtreleri"))
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = LX(TX("Sar\u0131 s\u00FCtuna de\u011Fer yaz. Birden \u00E7ok de\u011Feri ; ile ay\u0131r. Filtreyi kald\u0131rmak i\u00E7in T\u00FCm\u00FC yaz. Bo\u015F sat\u0131ra dokunulmaz. G\u00FCncellenen veri ar\u015Five de yaz\u0131l\u0131r."))
    ws.Columns(1).ColumnWidth = 28
    ws.Columns(2).ColumnWidth = 30
    ws.Columns(3).ColumnWidth = 34
    ws.Columns(4).ColumnWidth = 14
    ws.Columns(5).ColumnWidth = 28
    ws.Columns(6).ColumnWidth = 30
    ws.Columns(7).ColumnWidth = 44
    If r >= 6 Then
        ws.Range(ws.Cells(6, 6), ws.Cells(r, 6)).Interior.Color = RGB(255, 249, 219)
        ws.Range(ws.Cells(6, 6), ws.Cells(r, 6)).NumberFormat = "@"
        ws.AutoFilterMode = False
        ws.Range(ws.Cells(5, 1), ws.Cells(r, 7)).AutoFilter
    End If
    AddActionButton ws, "dugme_uygula", LX(TX("Uygula ve g\u00FCncelle")), ws.Range("A3").Left + 4, ws.Range("A3").Top, 150, "G_KupUygula"
    AddActionButton ws, "dugme_deger", LX(TX("Se\u00E7ili alan\u0131n de\u011Ferlerini getir")), ws.Range("B3").Left + 4, ws.Range("B3").Top, 190, "G_KupDegerler"
    AddActionButton ws, "dugme_oku", LX(TX("Alanlar\u0131 yeniden oku")), ws.Range("C3").Left + 4, ws.Range("C3").Top, 150, "G_KupPanel"
    AddActionButton ws, "dugme_yil", LX(TX("Y\u0131l\u0131 ar\u015Fivle")), ws.Range("E3").Left + 4, ws.Range("E3").Top, 120, "G_ArsYil"
    AddActionButton ws, "dugme_rapor", LX(TX("Ar\u015Fiv raporu")), ws.Range("F3").Left + 4, ws.Range("F3").Top, 120, "G_ArsRapor"
    ws.Rows(3).RowHeight = 26
    ws.Activate
    Application.ActiveWindow.FreezePanes = False
    ws.Range("A6").Select
    Application.ActiveWindow.FreezePanes = True
    Application.ActiveWindow.DisplayGridlines = False
    On Error GoTo 0
End Sub


' Yazilani kup uyelerine cevirir; bulunamayan varsa miss dolar
Private Function KupResolve(ByVal pf As Object, ByVal txt As String, ByRef miss As String) As Variant
    Dim vals As Variant, i As Long, out As String, it As Object, f As String, found As String, needScan As Boolean
    vals = KupValues(txt)
    For i = 0 To UBound(vals)
        If Not KupIsTech(CStr(vals(i))) Then needScan = True
    Next i
    Dim caps As String, names As String
    If needScan Then
        For Each it In pf.PivotItems
            caps = caps & vbLf & FoldTr(it.Caption)
            names = names & vbLf & it.Name
        Next it
    End If
    Dim capArr As Variant, nameArr As Variant, k As Long
    capArr = Split(caps, vbLf)
    nameArr = Split(names, vbLf)
    For i = 0 To UBound(vals)
        found = ""
        If KupIsTech(CStr(vals(i))) Then
            found = Trim$(CStr(vals(i)))
        Else
            f = FoldTr(CStr(vals(i)))
            For k = 1 To UBound(capArr)
                If capArr(k) = f Then
                    found = nameArr(k)
                    Exit For
                End If
            Next k
        End If
        If Len(found) = 0 Then
            miss = miss & IIf(Len(miss) > 0, ", ", "") & vals(i)
        Else
            out = out & IIf(Len(out) > 0, vbLf, "") & found
        End If
    Next i
    KupResolve = Split(out, vbLf)
End Function


Private Function KupApplyOne(ByVal pt As Object, ByVal tech As String, ByVal txt As String) As String
    Dim cf As Object, pf As Object, added As Boolean, members As Variant, miss As String
    On Error GoTo Fail
    Set cf = pt.CubeFields(tech)
    If cf.Orientation = 0 Then
        If KupIsAll(txt) Then Exit Function
        cf.Orientation = 3
        added = True
    End If
    Set pf = cf.PivotFields(1)
    If KupIsAll(txt) Then
        pf.ClearAllFilters
        Exit Function
    End If
    members = KupResolve(pf, txt, miss)
    If Len(miss) > 0 Then
        If added Then cf.Orientation = 0
        KupApplyOne = LX(TX("De\u011Fer bulunamad\u0131: ")) & miss
        Exit Function
    End If
    If cf.Orientation = 3 Then
        pf.ClearAllFilters
        If UBound(members) = 0 Then
            pf.EnableMultiplePageItems = False
            pf.CurrentPageName = members(0)
        Else
            pf.EnableMultiplePageItems = True
            pf.VisibleItemsList = members
        End If
    Else
        pf.VisibleItemsList = members
    End If
    Exit Function
Fail:
    KupApplyOne = Err.Description
    Err.Clear
End Function


Private Function KupRefresh(ByVal wb As Object, ByVal conn As String) As String
    Dim c As Object, keep As Boolean
    On Error GoTo Fail
    Set c = wb.Connections(conn)
    keep = c.OLEDBConnection.BackgroundQuery
    c.OLEDBConnection.BackgroundQuery = False
    c.Refresh
    c.OLEDBConnection.BackgroundQuery = keep
    Exit Function
Fail:
    KupRefresh = Err.Description
    Err.Clear
End Function


Public Sub G_KupUygula()
    Dim arc As String, wb As Object, ws As Object, sh As Object, pt As Object, r As Long, last As Long, conn As String, tech As String, txt As String, msg As String, nOk As Long, nBad As Long, nPt As Long, one As String, conns As String, p As Variant, i As Long, sum As String, nRef As Long, cf As Object
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Set ws = FindInBook(wb.Worksheets(1), "Kup_Panel")
    If ws Is Nothing Then
        Say LX(TX("\u00D6nce filtre panelini kur."))
        Exit Sub
    End If
    last = ws.Cells(ws.Rows.Count, 3).End(-4162).Row
    Application.ScreenUpdating = False
    Application.Cursor = 2
    For r = 6 To last
        txt = Trim$(CStr(ws.Cells(r, 6).Value))
        ws.Cells(r, 7).Value = ""
        If Len(txt) > 0 Then
            conn = CStr(ws.Cells(r, 1).Value)
            tech = CStr(ws.Cells(r, 3).Value)
            msg = ""
            nPt = 0
            For Each sh In wb.Worksheets
                For Each pt In sh.PivotTables
                    If KupIsOlap(pt) Then
                        If KupConn(pt) = conn Then
                            one = KupApplyOne(pt, tech, txt)
                            If Len(one) > 0 Then
                                msg = sh.Name & ": " & one
                            Else
                                nPt = nPt + 1
                            End If
                        End If
                    End If
                Next pt
            Next sh
            If Len(msg) > 0 Then
                ws.Cells(r, 7).Value = "'" & msg
                ws.Cells(r, 7).Font.Color = RGB(196, 59, 59)
                nBad = nBad + 1
            Else
                ws.Cells(r, 7).Value = "'" & nPt & LX(TX(" PivotTable uyguland\u0131"))
                ws.Cells(r, 7).Font.Color = RGB(10, 122, 85)
                nOk = nOk + 1
            End If
            If InStr(vbLf & conns, vbLf & conn & vbLf) = 0 Then conns = conns & conn & vbLf
        End If
    Next r
    ' Yalniz filtresi degisen degil, paneldeki butun kupler yenilenir
    conns = ""
    For r = 6 To last
        conn = CStr(ws.Cells(r, 1).Value)
        If Len(conn) > 0 Then
            If InStr(vbLf & conns, vbLf & conn & vbLf) = 0 Then conns = conns & conn & vbLf
        End If
    Next r
    p = Split(conns, vbLf)
    For i = 0 To UBound(p)
        If Len(p(i)) > 0 Then
            one = KupRefresh(wb, CStr(p(i)))
            If Len(one) > 0 Then
                sum = sum & vbCrLf & p(i) & LX(": yenilenemedi (") & one & ")"
            Else
                nRef = nRef + 1
            End If
        End If
    Next i
    ' Mevcut deger sutunu guncellenir
    For r = 6 To last
        For Each sh In wb.Worksheets
            For Each pt In sh.PivotTables
                If KupIsOlap(pt) Then
                    If KupConn(pt) = CStr(ws.Cells(r, 1).Value) Then
                        Set cf = Nothing
                        On Error Resume Next
                        Set cf = pt.CubeFields(CStr(ws.Cells(r, 3).Value))
                        On Error GoTo Fail
                        If Not cf Is Nothing Then
                            ws.Cells(r, 4).Value = "'" & KupOrient(cf.Orientation)
                            ws.Cells(r, 5).Value = "'" & KupCurrent(cf)
                            GoTo NextRow
                        End If
                    End If
                End If
            Next pt
        Next sh
NextRow:
    Next r
    Application.Cursor = -4143
    Application.ScreenUpdating = True
    ws.Activate
    ' Cekilen veri arsive yazilir (once yedek); arsiv hatasi filtre sonucunu bozmaz
    arc = ArsAfterApply(wb, conns)
    Say nOk & LX(TX(" filtre uyguland\u0131, ")) & nBad & LX(TX(" filtre uygulanamad\u0131. ")) & nRef & LX(TX(" k\u00FCp yenilendi.")) & sum & IIf(Len(arc) > 0, vbCrLf & arc, "")
    Exit Sub
Fail:
    Application.Cursor = -4143
    Application.ScreenUpdating = True
    Oops
End Sub


' Secili satirin alanindaki degerleri acilir liste yapar
Public Sub G_KupDegerler()
    Dim wb As Object, ws As Object, r As Long, conn As String, tech As String, sh As Object, pt As Object, target As Object, cf As Object, pf As Object, added As Boolean, wsL As Object, it As Object, n As Long, col As Long, lim As Boolean
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Set ws = Application.ActiveSheet
    If ws.Name <> "Kup_Panel" Then Exit Sub
    r = Application.ActiveCell.Row
    If r < 6 Or Len(CStr(ws.Cells(r, 3).Value)) = 0 Then
        Say LX(TX("\u00D6nce listeden bir alan sat\u0131r\u0131 se\u00E7."))
        Exit Sub
    End If
    conn = CStr(ws.Cells(r, 1).Value)
    tech = CStr(ws.Cells(r, 3).Value)
    For Each sh In wb.Worksheets
        For Each pt In sh.PivotTables
            If KupIsOlap(pt) Then
                If KupConn(pt) = conn And target Is Nothing Then Set target = pt
            End If
        Next pt
    Next sh
    If target Is Nothing Then Exit Sub
    Application.ScreenUpdating = False
    Application.Cursor = 2
    Set cf = target.CubeFields(tech)
    If cf.Orientation = 0 Then
        cf.Orientation = 3
        added = True
    End If
    Set pf = cf.PivotFields(1)
    Set wsL = FindInBook(ws, "Kup_Liste")
    If wsL Is Nothing Then
        Set wsL = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        wsL.Name = "Kup_Liste"
        wsL.Visible = 0
    End If
    col = r
    If col > 16000 Then col = 16000
    wsL.Columns(col).ClearContents
    For Each it In pf.PivotItems
        n = n + 1
        If n > 2000 Then
            lim = True
            Exit For
        End If
        wsL.Cells(n, col).Value = "'" & it.Caption
    Next it
    If added Then cf.Orientation = 0
    If n > 0 Then
        ws.Cells(r, 6).Validation.Delete
        ws.Cells(r, 6).Validation.Add Type:=3, AlertStyle:=2, Formula1:="=Kup_Liste!" & wsL.Range(wsL.Cells(1, col), wsL.Cells(IIf(lim, 2000, n), col)).Address
    End If
    Application.Cursor = -4143
    Application.ScreenUpdating = True
    ws.Activate
    ws.Cells(r, 6).Select
    Say IIf(lim, LX(TX("\u0130lk 2.000 de\u011Fer listelendi, di\u011Ferlerini elle yazabilirsin.")), n & LX(TX(" de\u011Fer listelendi. Sar\u0131 h\u00FCcredeki oktan se\u00E7ebilirsin.")))
    Exit Sub
Fail:
    Application.Cursor = -4143
    Application.ScreenUpdating = True
    Oops
End Sub

Public Sub K2TestMode(ByVal on1 As Boolean)
    mNoDraw = on1
End Sub


Private Function MergeLists(ByVal a As Variant, ByVal b As Variant) As Variant
    Dim out() As String, i As Long, n As Long
    n = UBound(a) + UBound(b) + 1
    ReDim out(0 To n)
    For i = 0 To UBound(a)
        out(i) = a(i)
    Next i
    For i = 0 To UBound(b)
        out(UBound(a) + 1 + i) = b(i)
    Next i
    MergeLists = out
End Function


Private Function K2Def(ByVal id As String) As Variant
    Dim c As Variant, i As Long, p As Variant
    c = K2Catalog()
    For i = 0 To UBound(c)
        p = Split(c(i), "|")
        If p(0) = id Then
            K2Def = p
            Exit Function
        End If
    Next i
    K2Def = Array(id, id, "", "", "T", 0, 0)
End Function

Private Function K2Label(ByVal id As String) As String
    K2Label = K2Def(id)(1)
End Function

Private Function K2Need(ByVal id As String) As String
    K2Need = K2Def(id)(3)
End Function

Private Function K2IsPivot(ByVal id As String) As Boolean
    K2IsPivot = (K2Def(id)(4) = "P")
End Function

Private Function K2SumOnly(ByVal id As String) As Boolean
    K2SumOnly = (InStr(";pie;donut;treemap;sunburst;pareto;waterfall;", ";" & id & ";") > 0)
End Function


Private Function K2SpecText(ByRef sp As GSpec) As String
    Dim s As String
    Select Case K2Need(sp.K)
        Case "num2": s = K2Label(sp.K) & ": " & sp.X & " ve " & sp.Y
        Case "num2g": s = K2Label(sp.K) & ": " & sp.Y & " / " & sp.Y2
        Case "xnum": s = K2Label(sp.K) & ": " & sp.Y & ", " & sp.X
        Case "xnum2": s = K2Label(sp.K) & ": " & sp.Y & " ve " & sp.Y2 & ", " & sp.X
        Case "dnum2": s = K2Label(sp.K) & ": " & sp.Y & " ve " & sp.Y2
        Case "d": s = K2Label(sp.K) & ": " & ValueCaption(sp)
        Case "yraw": s = K2Label(sp.K) & ": " & sp.Y
        Case "nums": s = K2Label(sp.K)
        Case "xdd": s = K2Label(sp.K) & ": " & sp.X & ", " & sp.X2 & " - " & sp.X3
        Case "gen": s = K2Label(sp.K) & ": " & sp.X
        Case "gennum": s = K2Label(sp.K) & ": " & sp.X & ", " & sp.Y
        Case "y": s = K2Label(sp.K) & ": " & ValueCaption(sp)
        Case Else
            s = K2Label(sp.K) & ": " & ValueCaption(sp)
            If K2Need(sp.K) <> "dx2" Then s = s & ", " & sp.X
            If Len(sp.X2) > 0 And K2Need(sp.K) <> "xd" Then s = s & ", " & sp.X2
    End Select
    K2SpecText = s
End Function


Private Function K2DimX(ByRef sp As GSpec) As String
    Select Case K2Need(sp.K)
        Case "x", "xx2", "xd", "xnum", "xnum2", "il", "xdd", "gen", "gennum", "gmap": K2DimX = sp.X
    End Select
End Function


Private Function ListDimOf(ByRef sp As GSpec) As String
    ListDimOf = K2DimX(sp)
End Function

Private Function K2X2IsDate(ByRef sp As GSpec) As Boolean
    If sp.Kind = "k2" Then K2X2IsDate = (K2Need(sp.K) = "xd")
End Function


' Listeye eklenecek butun birlesimler
Private Sub K2Enum(ByRef list() As GSpec, ByRef n As Long)
    Dim c As Variant, ci As Long, p As Variant, id As String, kn As String, i As Long, j As Long, v As Long
    Dim ds() As Long, nD As Long, ms() As Long, nM As Long, ts() As Long, nT As Long
    ReDim ds(1 To mPN)
    ReDim ms(1 To mPN)
    ReDim ts(1 To mPN)
    For i = 1 To mPN
        If mPKind(i) = K_CAT And mPUniq(i) >= 2 Then
            nD = nD + 1
            ds(nD) = i
        ElseIf mPKind(i) = K_NUM And mPUniq(i) > 1 Then
            nM = nM + 1
            ms(nM) = i
        ElseIf mPKind(i) = K_DATE And mPUniq(i) > 1 Then
            nT = nT + 1
            ts(nT) = i
        End If
    Next i
    c = K2Catalog()
    For ci = 0 To UBound(c)
        p = Split(c(ci), "|")
        id = p(0)
        kn = p(3)
        K2EnumMore list, n, id, kn, ds, nD, ms, nM, ts, nT
        For v = 0 To nM
            If v = 0 Then
                If kn = "x" Or kn = "xx2" Or kn = "d" Or kn = "dx2" Or kn = "xd" Or kn = "il" Then K2EnumV list, n, id, kn, "", "count", ds, nD, ts, nT
            Else
                K2EnumV list, n, id, kn, mPNames(ms(v)), K2DefaultAgg(id, ms(v)), ds, nD, ts, nT
            End If
        Next v
        If kn = "num2" Or kn = "num2g" Or kn = "xnum2" Or kn = "dnum2" Then
            For i = 1 To nM
                For j = 1 To nM
                    If i <> j And (kn <> "num2" Or i < j) Then K2EnumPair list, n, id, kn, ms(i), ms(j), ds, nD, ts, nT
                Next j
            Next i
        End If
    Next ci
End Sub


Private Function K2DefaultAgg(ByVal id As String, ByVal m As Long) As String
    If K2SumOnly(id) Or mPSum(m) Then K2DefaultAgg = "sum" Else K2DefaultAgg = "mean"
End Function


Private Sub K2Add(ByRef list() As GSpec, ByRef n As Long, ByVal id As String, ByVal x As String, ByVal x2 As String, ByVal y As String, ByVal y2 As String, ByVal agg As String)
    Dim before As Long
    before = n
    AddS list, n, "k2", x, x2, y, agg, "", False
    If n > before Then
        list(n).K = id
        list(n).Y2 = y2
    End If
End Sub


Private Sub K2EnumV(ByRef list() As GSpec, ByRef n As Long, ByVal id As String, ByVal kn As String, ByVal yy As String, ByVal agg As String, ByRef ds() As Long, ByVal nD As Long, ByRef ts() As Long, ByVal nT As Long)
    Dim i As Long, j As Long, t As Long
    Select Case kn
        Case "x", "xnum"
            If kn = "xnum" And Len(yy) = 0 Then Exit Sub
            If K2SumOnly(id) And Len(yy) > 0 Then
                If mPMin(ProfileIndex(yy)) < 0 And InStr(";pie;donut;treemap;sunburst;", ";" & id & ";") > 0 Then Exit Sub
            End If
            For i = 1 To nD
                K2Add list, n, id, mPNames(ds(i)), "", yy, "", agg
            Next i
        Case "xx2"
            For i = 1 To nD
                For j = 1 To nD
                    If i <> j And mPUniq(ds(j)) <= 40 Then K2Add list, n, id, mPNames(ds(i)), mPNames(ds(j)), yy, "", agg
                Next j
            Next i
        Case "d"
            For t = 1 To nT
                K2Add list, n, id, mPNames(ts(t)), "", yy, "", agg
            Next t
        Case "dx2"
            For t = 1 To nT
                For i = 1 To nD
                    If mPUniq(ds(i)) <= 30 Then K2Add list, n, id, mPNames(ts(t)), mPNames(ds(i)), yy, "", agg
                Next i
            Next t
        Case "xd"
            For t = 1 To nT
                For i = 1 To nD
                    K2Add list, n, id, mPNames(ds(i)), mPNames(ts(t)), yy, "", agg
                Next i
            Next t
        Case "y"
            If Len(yy) > 0 Then K2Add list, n, id, "", "", yy, "", agg
        Case "il"
            For i = 1 To nD
                If GeoIs(ds(i)) Then K2Add list, n, id, mPNames(ds(i)), "", yy, "", agg
            Next i
    End Select
End Sub


Private Sub K2EnumPair(ByRef list() As GSpec, ByRef n As Long, ByVal id As String, ByVal kn As String, ByVal a As Long, ByVal b As Long, ByRef ds() As Long, ByVal nD As Long, ByRef ts() As Long, ByVal nT As Long)
    Dim i As Long, t As Long
    Select Case kn
        Case "num2"
            K2Add list, n, id, mPNames(a), "", mPNames(b), "", ""
        Case "num2g"
            K2Add list, n, id, "", "", mPNames(a), mPNames(b), K2DefaultAgg(id, a)
        Case "xnum2"
            For i = 1 To nD
                K2Add list, n, id, mPNames(ds(i)), "", mPNames(a), mPNames(b), K2DefaultAgg(id, a)
            Next i
        Case "dnum2"
            For t = 1 To nT
                K2Add list, n, id, mPNames(ts(t)), "", mPNames(a), mPNames(b), K2DefaultAgg(id, a)
            Next t
    End Select
End Sub


' ---------- Komutlar ----------

Private Function ColListText(ByVal kind As Long, ByRef idx() As Long) As String
    Dim c As Long, s As String, n As Long
    ReDim idx(1 To mPN + 1)
    For c = 1 To mPN
        If mPKind(c) = kind Then
            n = n + 1
            idx(n) = c
            s = s & n & " = " & mPNames(c) & vbCrLf
        End If
    Next c
    idx(mPN + 1) = n
    ColListText = s
End Function


Private Function PickCol(ByVal kind As Long, ByVal prompt As String, ByVal allowCount As Boolean, ByVal avoid As String, ByRef nm As String) As Boolean
    Dim idx() As Long, s As String, n As Long, ans As String, k As Long, def As String, i As Long
    s = ColListText(kind, idx)
    n = idx(mPN + 1)
    If n = 0 And Not allowCount Then
        Say LX(TX("Tabloda bu grafik i\u00E7in uygun s\u00FCtun yok: ")) & prompt
        Exit Function
    End If
    If n = 1 And Not allowCount Then
        If mPNames(idx(1)) = avoid Then
            Say LX(TX("Bu grafik i\u00E7in iki farkl\u0131 s\u00FCtun gerekir."))
            Exit Function
        End If
        nm = mPNames(idx(1))
        PickCol = True
        Exit Function
    End If
    def = "1"
    For i = 1 To n
        If mPNames(idx(i)) <> avoid Then
            def = CStr(i)
            Exit For
        End If
    Next i
    If allowCount Then s = s & LX(TX("0 = Kay\u0131t say\u0131s\u0131")) & vbCrLf
    If Not AskTextUI(prompt & vbCrLf & vbCrLf & s, def, ans) Then Exit Function
    ans = Trim$(ans)
    If Not IsDigitsOnly(ans) Then Exit Function
    k = CLng(ans)
    If k = 0 And allowCount Then
        nm = ""
        PickCol = True
    ElseIf k >= 1 And k <= n Then
        nm = mPNames(idx(k))
        PickCol = True
    End If
End Function


Private Sub K2MapOffline(ByRef sp As GSpec)
    Dim names() As String, vals() As Double, n As Long, i As Long, hay As String
    If sp.Kind <> "map" Then Exit Sub
    n = TopCats(sp.X, sp.Y, sp.Agg, 81, names, vals)
    hay = MapFoldNames("tr")
    For i = 1 To n
        If InStr(hay, "|" & FoldTr(names(i)) & "|") > 0 Or Len(RegionName(FoldTr(names(i)))) > 0 Then
            sp.Kind = "k2"
            sp.K = "mapTR"
            Exit Sub
        End If
    Next i
    sp.Kind = "bar"
End Sub


Private Sub K2FlushNote()
    If Len(mKNote) > 0 Then
        Say mKNote
        mKNote = ""
    End If
End Sub


Private Function SrcRef(ByVal c As Long) As String
    SrcRef = "'" & Replace(mPWs.Name, "'", "''") & "'!$" & ColLetters(mPCol1 + c - 1) & "$" & mPFirst & ":$" & ColLetters(mPCol1 + c - 1) & "$" & mPLast
End Function

Private Function SrcByName(ByVal nm As String) As String
    SrcByName = SrcRef(ProfileIndex(nm))
End Function


Public Function ValF(ByVal yRef As String, ByVal agg As String, ByVal crit As String) As String
    If Len(yRef) = 0 Or agg = "count" Then
        ValF = "COUNTIFS(" & crit & ")"
    ElseIf agg = "mean" Then
        ValF = "IFERROR(AVERAGEIFS(" & yRef & "," & crit & "),0)"
    Else
        ValF = "SUMIFS(" & yRef & "," & crit & ")"
    End If
End Function


Private Function YRefOf(ByVal nm As String) As String
    If Len(nm) > 0 Then YRefOf = SrcByName(nm)
End Function


Private Function TotF(ByVal nm As String, ByVal agg As String) As String
    If Len(nm) = 0 Or agg = "count" Then
        TotF = "ROWS(" & SrcRef(1) & ")"
    ElseIf agg = "mean" Then
        TotF = "AVERAGE(" & SrcByName(nm) & ")"
    Else
        TotF = "SUM(" & SrcByName(nm) & ")"
    End If
End Function


Private Function CatCrit(ByVal xRef As String, ByVal cellAddr As String) As String
    CatCrit = xRef & ",""=""&" & cellAddr
End Function

Private Function PerCrit(ByVal dRef As String, ByVal a As String, ByVal b As String) As String
    PerCrit = dRef & ","">=""&" & a & "," & dRef & ",""<""&" & b
End Function


Private Function SourceColumn(ByVal c As Long) As Variant
    SourceColumn = mPWs.Range(mPWs.Cells(mPFirst, mPCol1 + c - 1), mPWs.Cells(mPLast, mPCol1 + c - 1)).Value
End Function


Private Function IsNumV(ByVal v As Variant) As Boolean
    Select Case VarType(v)
        Case vbDouble, vbCurrency, vbLong, vbInteger, vbSingle: IsNumV = True
    End Select
End Function


' Kategorileri buyukten kucuge verir. Buyuk kucuk harf ayrimi SUMIFS gibi yok sayilir.
Private Function TopCats(ByVal xName As String, ByVal yName As String, ByVal agg As String, ByVal limit As Long, ByRef names() As String, ByRef vals() As Double) As Long
    Dim xv As Variant, yv As Variant, seen As Object, r As Long, n As Long, nR As Long, k As Long, key As String, cnt() As Double, sm() As Double, nm() As String, i As Long, j As Long, ord() As Long, t As Long, v() As Double
    xv = SourceColumn(ProfileIndex(xName))
    If Len(yName) > 0 Then yv = SourceColumn(ProfileIndex(yName))
    nR = UBound(xv, 1)
    Set seen = NewSet()
    ReDim nm(1 To 64)
    ReDim sm(1 To 64)
    ReDim cnt(1 To 64)
    For r = 1 To nR
        If Not IsEmpty(xv(r, 1)) Then
            key = LCase$(CStr(xv(r, 1)))
            If Len(key) > 0 Then
                k = IndexGet(seen, key)
                If k = 0 Then
                    n = n + 1
                    If n > UBound(nm) Then
                        ReDim Preserve nm(1 To n * 2)
                        ReDim Preserve sm(1 To n * 2)
                        ReDim Preserve cnt(1 To n * 2)
                    End If
                    k = n
                    IndexPut seen, key, k
                    nm(k) = CStr(xv(r, 1))
                End If
                If Len(yName) = 0 Or agg = "count" Then
                    cnt(k) = cnt(k) + 1
                ElseIf IsNumV(yv(r, 1)) Then
                    sm(k) = sm(k) + yv(r, 1)
                    cnt(k) = cnt(k) + 1
                End If
            End If
        End If
    Next r
    If n = 0 Then Exit Function
    ReDim v(1 To n)
    ReDim ord(1 To n)
    For i = 1 To n
        ord(i) = i
        If Len(yName) = 0 Or agg = "count" Then
            v(i) = cnt(i)
        ElseIf agg = "mean" Then
            If cnt(i) > 0 Then v(i) = sm(i) / cnt(i)
        Else
            v(i) = sm(i)
        End If
    Next i
    For i = 2 To n
        t = ord(i)
        j = i - 1
        Do While j >= 1
            If v(ord(j)) >= v(t) Then Exit Do
            ord(j + 1) = ord(j)
            j = j - 1
        Loop
        ord(j + 1) = t
    Next i
    mKOther = (n > limit)
    If n > limit Then n = limit
    ReDim names(1 To n)
    ReDim vals(1 To n)
    For i = 1 To n
        names(i) = nm(ord(i))
        vals(i) = v(ord(i))
    Next i
    TopCats = n
End Function


' Donem baslari: ay veya gun
Private Function PeriodStarts(ByVal dName As String, ByRef p() As Double) As String
    Dim c As Long, mn As Double, mx As Double, n As Long, g As String, cur As Double, y As Long, m As Long
    c = ProfileIndex(dName)
    mn = mPMin(c)
    mx = mPMax(c)
    If mx - mn >= 40 Then g = "month" Else g = "day"
    ReDim p(1 To 1)
    If g = "month" Then
        y = Year(mn)
        m = Month(mn)
        cur = CDbl(DateSerial(y, m, 1))
    Else
        cur = Int(mn)
    End If
    Do While cur <= mx
        n = n + 1
        ReDim Preserve p(1 To n)
        p(n) = cur
        If g = "month" Then
            m = m + 1
            cur = CDbl(DateSerial(y, m, 1))
        Else
            cur = cur + 1
        End If
        If n >= 600 Then Exit Do
    Loop
    PeriodStarts = g
End Function


Private Function NextEdge(ByVal cellAddr As String, ByVal g As String) As String
    If g = "month" Then NextEdge = "EDATE(" & cellAddr & ",1)" Else NextEdge = cellAddr & "+1"
End Function


Private Sub K2Hdr(ByVal wsH As Object, ByVal hdrs As Variant)
    Dim i As Long
    For i = 0 To UBound(hdrs)
        wsH.Cells(3, mKB + i).Value = "'" & hdrs(i)
    Next i
    mKC = UBound(hdrs) + 1
End Sub


Private Sub K2CatRows(ByVal wsH As Object, ByRef sp As GSpec, ByVal limit As Long, ByVal withOther As Boolean)
    Dim names() As String, vals() As Double, n As Long, i As Long, xr As String, yr As String, a As String
    n = TopCats(sp.X, sp.Y, sp.Agg, limit, names, vals)
    xr = SrcByName(sp.X)
    yr = YRefOf(sp.Y)
    K2Hdr wsH, Array(sp.X, ValueCaption(sp))
    For i = 1 To n
        wsH.Cells(3 + i, mKB).Value = "'" & names(i)
        a = wsH.Cells(3 + i, mKB).Address
        wsH.Cells(3 + i, mKB + 1).Formula = "=" & ValF(yr, sp.Agg, CatCrit(xr, a))
    Next i
    If withOther And mKOther And sp.Agg <> "mean" And n > 0 Then
        n = n + 1
        wsH.Cells(3 + n, mKB).Value = LX(TX("Di\u011Fer"))
        wsH.Cells(3 + n, mKB + 1).Formula = "=SUM(" & IIf(Len(sp.Y) = 0 Or sp.Agg = "count", "COUNTIFS(" & xr & ",""?*"")", YRefOf(sp.Y)) & ")-SUM(" & wsH.Range(wsH.Cells(4, mKB + 1), wsH.Cells(2 + n, mKB + 1)).Address & ")"
    End If
    mKN = n
End Sub


Private Sub K2TimeRows(ByVal wsH As Object, ByRef sp As GSpec)
    Dim p() As Double, g As String, i As Long, dr As String, yr As String, a As String
    g = PeriodStarts(sp.X, p)
    dr = SrcByName(sp.X)
    yr = YRefOf(sp.Y)
    For i = 1 To UBound(p)
        wsH.Cells(3 + i, mKB).Value = p(i)
        wsH.Cells(3 + i, mKB).NumberFormat = IIf(g = "month", "mmm yy", "dd.mm.yyyy")
        a = wsH.Cells(3 + i, mKB).Address
        wsH.Cells(3 + i, mKB + 1).Formula = "=" & ValF(yr, sp.Agg, PerCrit(dr, a, NextEdge(a, g)))
    Next i
    mKN = UBound(p)
End Sub


Private Function CellA(ByVal wsH As Object, ByVal r As Long, ByVal c As Long) As String
    CellA = wsH.Cells(r, c).Address(False, False)
End Function

Private Function RangeA(ByVal wsH As Object, ByVal r0 As Long, ByVal c0 As Long, ByVal r1 As Long, ByVal c1 As Long) As String
    RangeA = wsH.Range(wsH.Cells(r0, c0), wsH.Cells(r1, c1)).Address(False, False)
End Function


' Yardimci tabloyu yazar: 3. satir baslik, sonraki satirlar veri, ilk sutun etiket
Public Sub K2Place(ByVal ws As Object, ByVal wsH As Object, ByRef sp As GSpec, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double)
    Dim title As String, ch As Object, s As Object, i As Long, blue As Long, orange As Long
    blue = RGB(42, 120, 214)
    orange = RGB(232, 100, 45)
    If sp.K = "tLine" Then
        title = ValueCaption(sp)
    ElseIf sp.K = "tBar" Then
        title = ValueCaption(sp) & ", " & sp.X
    Else
        title = K2SpecText(sp)
    End If
    Select Case sp.K
        Case "calendar"
            K2Calendar sp
            Exit Sub
        Case "corr"
            K2Corr
            Exit Sub
        Case "season"
            K2Season sp
            Exit Sub
        Case "smallMult"
            K2SmallMult sp
            Exit Sub
        Case "kpiSeg", "kpiDuo", "kpiBars", "kpiBelow", "kpiArea", "genCard", "genPicto"
            K2KpiMore ws, wsH, sp
            Exit Sub
        Case "sparkT"
            K2SparkTable sp
            Exit Sub
        Case "kpiBig", "kpiDelta", "kpiSpark", "kpiTarget", "kpiProg", "kpiTop", "kpiLow", "kpiStrip"
            K2Kpi ws, wsH, sp
            Exit Sub
    End Select
    If K2IsGeo(sp.K) Then
        K2MapPlace ws, wsH, sp, x, y, w, h
        Exit Sub
    End If
    K2Helper wsH, sp
    If mKC = 0 And mKN = 0 Then K2Helper2 wsH, sp
    If mKN = 0 Then
        If Len(mKNote) = 0 Then mKNote = LX(TX("Bu se\u00E7im i\u00E7in g\u00F6sterilecek veri yok."))
        Exit Sub
    End If
    If mNoDraw Then Exit Sub
    Select Case sp.K
        Case "tLine"
            Set ch = NewCh(ws, x, y, w, h, 4, title, False)
            FillSer AddSer(ch, wsH, 1), blue
        Case "tBar"
            Set ch = NewCh(ws, x, y, w, h, 57, title, False)
            FillSer AddSer(ch, wsH, 1), blue
            On Error Resume Next
            ch.Axes(1).ReversePlotOrder = True
            On Error GoTo 0
        Case "lollipop"
            Set ch = NewCh(ws, x, y, w, h, 65, title, False)
            Set s = AddSer(ch, wsH, 1)
            On Error Resume Next
            LineOff s
            s.MarkerStyle = 8
            s.MarkerSize = 10
            s.HasErrorBars = True
            s.ErrorBar 1, 3, 2, 100
            On Error GoTo 0
        Case "cumul"
            Set ch = NewCh(ws, x, y, w, h, 4, title, False)
            FillSer AddSer(ch, wsH, 2), blue
        Case "moving"
            Set ch = NewCh(ws, x, y, w, h, 4, title, True)
            AddSer ch, wsH, 1
            AddSer ch, wsH, 2
        Case "yoy"
            Set ch = NewCh(ws, x, y, w, h, 65, title, True)
            For i = 1 To mKC - 1
                AddSer ch, wsH, i
            Next i
        Case "slope"
            Set ch = NewCh(ws, x, y, w, h, 65, title, True)
            For i = 1 To mKN
                Set s = ch.SeriesCollection.NewSeries
                s.Name = "='" & wsH.Name & "'!" & wsH.Cells(3 + i, mKB).Address
                s.XValues = wsH.Range(wsH.Cells(3, mKB + 1), wsH.Cells(3, mKB + 2))
                s.Values = wsH.Range(wsH.Cells(3 + i, mKB + 1), wsH.Cells(3 + i, mKB + 2))
            Next i
        Case "pareto"
            Set ch = NewCh(ws, x, y, w, h, 51, title, True)
            FillSer AddSer(ch, wsH, 1), blue
            Set s = AddSer(ch, wsH, 2)
            s.ChartType = 65
            s.AxisGroup = 2
            On Error Resume Next
            ch.Axes(2, 2).MinimumScale = 0
            ch.Axes(2, 2).MaximumScale = 1
            ch.Axes(2, 2).TickLabels.NumberFormat = "0%"
            On Error GoTo 0
        Case "waterfall"
            Set ch = NewCh(ws, x, y, w, h, 52, title, False)
            Set s = AddSer(ch, wsH, 2)
            On Error Resume Next
            FillOff s
            LineOff s
            On Error GoTo 0
            FillSer AddSer(ch, wsH, 3), blue
            FillSer AddSer(ch, wsH, 4), orange
            On Error Resume Next
            ch.ChartGroups(1).GapWidth = 45
            ch.ChartGroups(1).Overlap = 100
            On Error GoTo 0
            If Application.WorksheetFunction.Min(wsH.Range(wsH.Cells(4, mKB + 5), wsH.Cells(3 + mKN, mKB + 5))) < 0 Then mKNote = LX(TX("Birikimli de\u011Fer s\u0131f\u0131r\u0131n alt\u0131na indi\u011Fi i\u00E7in \u015Felalenin baz\u0131 \u00E7ubuklar\u0131 tam \u00F6l\u00E7ekli g\u00F6r\u00FCnmeyebilir. Tablo do\u011Frudur."))
        Case "treemap", "funnel", "sunburst", "box", "scatterL", "bubble", "combo", "bullet", "dumbbell", "variance", "gauge"
            K2Draw2 ws, wsH, sp, x, y, w, h, title, blue, orange
        Case "kpiGauge"
            sp.K = "gauge"
            K2Helper wsH, sp
            K2Draw2 ws, wsH, sp, x, y, w, h, title, blue, orange
        Case Else
            K2Draw3 ws, wsH, sp, x, y, w, h, title, blue, orange
    End Select
End Sub


Private Sub LineOff(ByVal s As Object)
    s.Format.Line.Visible = False
End Sub

Private Sub FillOff(ByVal s As Object)
    s.Format.Fill.Visible = False
End Sub


Private Function PctText(ByVal v As Double) As String
    PctText = CStr(Round(v * 100, 1)) & "%"
End Function


Private Function RegionName(ByVal f As String) As String
    Select Case f
        Case "marmara", "ege", "akdeniz", "ic anadolu", "karadeniz", "dogu anadolu", "guneydogu anadolu": RegionName = f
    End Select
End Function


Private Function SecondDateCol() As Long
    Dim c As Long, seen As Long
    For c = 1 To mPN
        If mPKind(c) = K_DATE And mPUniq(c) > 1 Then
            seen = seen + 1
            If seen = 2 Then
                SecondDateCol = c
                Exit Function
            End If
        End If
    Next c
End Function


Private Sub HeaderAt(ByVal ws As Object, ByVal r As Long, ByVal items As Variant)
    Dim i As Long
    For i = 0 To UBound(items)
        ws.Cells(r, i + 1).Value = "'" & items(i)
        ws.Cells(r, i + 1).Font.Bold = True
    Next i
End Sub


' ---------- KPI kartlari ----------

Private Function WordCol(ByVal kind As Long, ByVal words As String, ByVal avoid As Long) As Long
    Dim c As Long, w As Variant, i As Long, f As String
    w = Split(words, ",")
    For i = 0 To UBound(w)
        For c = 1 To mPN
            If mPKind(c) = kind And mPUniq(c) > 1 And c <> avoid And (kind <> K_CAT Or mPUniq(c) <= 200) Then
                f = " " & FoldTr(mPNames(c))
                If Len(w(i)) > 0 And InStr(f, " " & w(i)) > 0 Then
                    WordCol = c
                    Exit Function
                End If
            End If
        Next c
    Next i
    If kind = K_NUM Then
        c = BestMeasure()
        If c > 0 And c <> avoid Then
            WordCol = c
            Exit Function
        End If
    End If
    For c = 1 To mPN
        If mPKind(c) = kind And mPUniq(c) > 1 And c <> avoid And (kind <> K_CAT Or mPUniq(c) <= 200) Then
            WordCol = c
            Exit Function
        End If
    Next c
End Function


Public Function WordHit(ByVal folded As String, ByVal words As String) As Boolean
    Dim w As Variant, i As Long
    w = Split(words, ",")
    For i = 0 To UBound(w)
        If InStr(" " & folded, " " & w(i)) > 0 Then
            WordHit = True
            Exit Function
        End If
    Next i
End Function


Private Function FormulaCells(ByVal ws As Object) As Object
    On Error Resume Next
    Set FormulaCells = ws.UsedRange.SpecialCells(-4123)
    If Err.Number <> 0 Then Set FormulaCells = Nothing
    Err.Clear
    On Error GoTo 0
End Function


' Sayfa sayfa formul taramasi; satirlari rapora yazar
Public Function ListFromColumn(ByVal src As Object, ByVal ws As Object, ByVal c0 As Long) As String
    Dim region As Object, col As Long, r As Long, r0 As Long, r1 As Long, s As Object, n As Long, v As Variant, k As String
    Set region = src.CurrentRegion
    col = src.Column
    r0 = region.Row + 1
    r1 = region.Row + region.Rows.Count - 1
    Set s = NewSet()
    For r = r0 To r1
        v = src.Worksheet.Cells(r, col).Value
        If Not IsEmpty(v) Then
            k = CStr(v)
            If Len(k) > 0 Then
                If IndexGet(s, k) = 0 Then
                    n = n + 1
                    IndexPut s, k, n
                    ws.Cells(n, c0).Value = "'" & k
                End If
            End If
        End If
    Next r
    If n > 0 Then ListFromColumn = "='" & ws.Name & "'!" & ws.Range(ws.Cells(1, c0), ws.Cells(n, c0)).Address
End Function


' ---------- QR kod ve barkod ----------

Private Function RibLab(ByVal id As String, ByVal label As String) As String
    On Error Resume Next
    mRibTr.Remove id
    mRibTr.Add label, id
    On Error GoTo 0
    RibLab = "id=""" & id & """ getLabel=""RibbonLabel"""
End Function


Private Function RibEq(ByVal a As String, ByVal b As String) As Boolean
    RibEq = (a = b) Or (LX(a) = LX(b))
End Function


' Grup bir bolum planinda adiyla geciyor mu
Private Function RegionShare(ByVal joined As String) As Double
    Dim p As Variant, i As Long, n As Long, hit As Long
    p = Split(joined, vbLf)
    For i = 0 To UBound(p)
        If Len(p(i)) > 0 Then
            n = n + 1
            If Len(RegionName(FoldTr(CStr(p(i))))) > 0 Then hit = hit + 1
        End If
    Next i
    If n >= 2 And hit >= 2 Then RegionShare = hit / n
End Function


Private Sub K2EnumMore(ByRef list() As GSpec, ByRef n As Long, ByVal id As String, ByVal kn As String, ByRef ds() As Long, ByVal nD As Long, ByRef ms() As Long, ByVal nM As Long, ByRef ts() As Long, ByVal nT As Long)
    Dim i As Long, j As Long, t As Long, c As Long, fl As String, ml As String, before As Long, mid As String
    Select Case kn
        Case "yraw"
            For i = 1 To nM
                K2Add list, n, id, "", "", mPNames(ms(i)), "", ""
            Next i
        Case "nums"
            If nM >= 2 Then K2Add list, n, id, "", "", "", "", ""
        Case "xdd"
            For i = 1 To nD
                For t = 1 To nT
                    For j = 1 To nT
                        If t <> j Then
                            before = n
                            K2Add list, n, id, mPNames(ds(i)), mPNames(ts(t)), "", "", ""
                            If n > before Then list(n).X3 = mPNames(ts(j))
                        End If
                    Next j
                Next t
            Next i
        Case "gen", "gennum"
            For c = 1 To mPN
                fl = ""
                ml = ""
                If GenderColumn(c, fl, ml) Then
                    If kn = "gen" Then
                        K2Add list, n, id, mPNames(c), "", "", "", "count"
                    Else
                        For i = 1 To nM
                            K2Add list, n, id, mPNames(c), "", mPNames(ms(i)), "", ""
                        Next i
                    End If
                End If
            Next c
        Case "gmap"
            mid = K2MapId(id)
            For i = 1 To nD
                If Len(mPVals(ds(i))) > 0 Then
                    If GeoFitShare(mPVals(ds(i)), mid) >= 0.6 Or (mid = "tr" And RegionShare(mPVals(ds(i))) >= 0.6) Then
                        K2Add list, n, id, mPNames(ds(i)), "", "", "", "count"
                        For j = 1 To nM
                            K2Add list, n, id, mPNames(ds(i)), "", mPNames(ms(j)), "", K2DefaultAgg(id, ms(j))
                        Next j
                    End If
                End If
            Next i
    End Select
End Sub


Public Function K2Catalog() As Variant
    Dim s As String
    s = s & TX("stackC|Y\u0131\u011F\u0131lm\u0131\u015F s\u00FCtun|S\u00FCtun ve \u00E7ubuk|xx2|P|52|1") & vbLf
    s = s & TX("stack100C|%100 y\u0131\u011F\u0131lm\u0131\u015F s\u00FCtun|S\u00FCtun ve \u00E7ubuk|xx2|P|53|1") & vbLf
    s = s & TX("stackB|Y\u0131\u011F\u0131lm\u0131\u015F \u00E7ubuk|S\u00FCtun ve \u00E7ubuk|xx2|P|58|0") & vbLf
    s = s & TX("stack100B|%100 y\u0131\u011F\u0131lm\u0131\u015F \u00E7ubuk|S\u00FCtun ve \u00E7ubuk|xx2|P|59|0") & vbLf
    s = s & TX("cluster|K\u00FCmelenmi\u015F s\u00FCtun|S\u00FCtun ve \u00E7ubuk|xx2|P|51|1") & vbLf
    s = s & TX("column|S\u00FCtun|S\u00FCtun ve \u00E7ubuk|x|P|51|0") & vbLf
    s = s & TX("rank|\u0130lk 10 s\u0131ralamas\u0131|S\u00FCtun ve \u00E7ubuk|x|P|57|0") & vbLf
    s = s & TX("lollipop|Lolipop|S\u00FCtun ve \u00E7ubuk|x|T|0|0") & vbLf
    s = s & TX("lineMark|\u0130\u015Faretli \u00E7izgi|\u00C7izgi ve alan|d|P|65|1") & vbLf
    s = s & TX("area|Alan|\u00C7izgi ve alan|d|P|1|1") & vbLf
    s = s & TX("cumul|K\u00FCm\u00FClatif|\u00C7izgi ve alan|d|T|0|1") & vbLf
    s = s & TX("moving|Hareketli ortalama|\u00C7izgi ve alan|d|T|0|1") & vbLf
    s = s & TX("yoy|Y\u0131llara g\u00F6re ayl\u0131k k\u0131yas|\u00C7izgi ve alan|d|T|0|1") & vbLf
    s = s & TX("lineStack|Y\u0131\u011F\u0131lm\u0131\u015F alan|\u00C7izgi ve alan|dx2|P|76|1") & vbLf
    s = s & TX("area100|%100 y\u0131\u011F\u0131lm\u0131\u015F alan|\u00C7izgi ve alan|dx2|P|77|1") & vbLf
    s = s & TX("multiLine|\u00C7ok seri \u00E7izgi|\u00C7izgi ve alan|dx2|P|4|1") & vbLf
    s = s & TX("pie|Pasta|Pay ve par\u00E7a|x|P|5|0") & vbLf
    s = s & TX("donut|Halka|Pay ve par\u00E7a|x|P|-4120|0") & vbLf
    s = s & TX("treemap|A\u011Fa\u00E7 haritas\u0131|Pay ve par\u00E7a|x|T|0|1") & vbLf
    s = s & TX("sunburst|G\u00FCne\u015F patlamas\u0131|Pay ve par\u00E7a|xx2|T|0|0") & vbLf
    s = s & TX("funnel|Huni|Pay ve par\u00E7a|x|T|0|0") & vbLf
    s = s & TX("pareto|Pareto|Pay ve par\u00E7a|x|T|0|1") & vbLf
    s = s & TX("waterfall|\u015Eelale|Pay ve par\u00E7a|x|T|0|1") & vbLf
    s = s & TX("scatterL|\u00C7izgili da\u011F\u0131l\u0131m|\u0130li\u015Fki|num2|T|0|0") & vbLf
    s = s & TX("bubble|Kabarc\u0131k|\u0130li\u015Fki|xnum2|T|0|0") & vbLf
    s = s & TX("radar|Radar|\u0130li\u015Fki|x|P|-4151|0") & vbLf
    s = s & TX("radarFill|Dolgulu radar|\u0130li\u015Fki|x|P|82|0") & vbLf
    s = s & TX("box|Kutu|\u0130li\u015Fki|xnum|T|0|1") & vbLf
    s = s & TX("combo|Birle\u015Fik s\u00FCtun ve \u00E7izgi|Hedef ve k\u0131yas|dnum2|T|0|1") & vbLf
    s = s & TX("bullet|Hedef \u00E7izgili \u00E7ubuk|Hedef ve k\u0131yas|xnum2|T|0|0") & vbLf
    s = s & TX("gauge|G\u00F6sterge|Hedef ve k\u0131yas|num2g|T|0|0") & vbLf
    s = s & TX("dumbbell|Halter (iki \u00F6l\u00E7\u00FC fark\u0131)|Hedef ve k\u0131yas|xnum2|T|0|0") & vbLf
    s = s & TX("variance|Fark s\u00FCtunu|Hedef ve k\u0131yas|xnum2|T|0|1") & vbLf
    s = s & TX("slope|E\u011Fim (ilk ve son y\u0131l)|Hedef ve k\u0131yas|xd|T|0|0") & vbLf
    s = s & TX("calendar|Takvim \u0131s\u0131 haritas\u0131|Tablo|d|T|0|1") & vbLf
    s = s & TX("sparkT|K\u00FC\u00E7\u00FCk \u00E7izgili tablo|Tablo|xd|T|0|1") & vbLf
    s = s & TX("kpiBig|KPI kart\u0131|KPI|y|T|0|0") & vbLf
    s = s & TX("kpiDelta|KPI ve de\u011Fi\u015Fim|KPI|y|T|0|0") & vbLf
    s = s & TX("kpiSpark|KPI ve k\u00FC\u00E7\u00FCk \u00E7izgi|KPI|y|T|0|0") & vbLf
    s = s & "kpiTarget|KPI ve hedef|KPI|num2g|T|0|0" & vbLf
    s = s & TX("kpiProg|\u0130lerleme \u00E7ubu\u011Fu|KPI|num2g|T|0|0") & vbLf
    s = s & TX("kpiTop|En y\u00FCksek kart\u0131|KPI|x|T|0|0") & vbLf
    s = s & TX("kpiLow|En d\u00FC\u015F\u00FCk kart\u0131|KPI|x|T|0|0") & vbLf
    s = s & TX("kpiStrip|KPI \u015Feridi|KPI|y|T|0|0") & vbLf
    s = s & TX("mapBub|\u0130l kabarc\u0131k haritas\u0131|Harita|il|T|0|1") & vbLf
    s = s & TX("dot|Nokta|S\u00FCtun ve \u00E7ubuk|x|T|0|0") & vbLf
    s = s & TX("butterfly|\u00C7ift y\u00F6nl\u00FC \u00E7ubuk|S\u00FCtun ve \u00E7ubuk|xnum2|T|0|0") & vbLf
    s = s & TX("varwidth|De\u011Fi\u015Fken geni\u015Flikli s\u00FCtun|S\u00FCtun ve \u00E7ubuk|xnum2|T|0|1") & vbLf
    s = s & TX("marimekko|Marimekko|Pay ve par\u00E7a|xx2|T|0|1") & vbLf
    s = s & TX("spectrum|Durum spektrumu|Pay ve par\u00E7a|x|T|0|1") & vbLf
    s = s & TX("density|Yo\u011Funluk e\u011Frisi|\u0130li\u015Fki|yraw|T|0|1") & vbLf
    s = s & TX("ecdf|K\u00FCm\u00FClatif da\u011F\u0131l\u0131m|\u0130li\u015Fki|yraw|T|0|0") & vbLf
    s = s & TX("regScatter|E\u011Filim \u00E7izgili da\u011F\u0131l\u0131m|\u0130li\u015Fki|num2|T|0|0") & vbLf
    s = s & TX("corr|Korelasyon matrisi|\u0130li\u015Fki|nums|T|0|1") & vbLf
    s = s & TX("gantt|Gantt|Proje ve s\u00FCre\u00E7|xdd|T|0|1") & vbLf
    s = s & TX("milestone|Kilometre ta\u015F\u0131 yol haritas\u0131|Proje ve s\u00FCre\u00E7|xd|T|0|1") & vbLf
    s = s & TX("bottleneck|S\u00FCre\u00E7 ve darbo\u011Faz|Proje ve s\u00FCre\u00E7|xnum|T|0|0") & vbLf
    s = s & TX("ring|\u0130lerleme halkas\u0131|Hedef ve k\u0131yas|num2g|T|0|0") & vbLf
    s = s & TX("thermo|Termometre|Hedef ve k\u0131yas|num2g|T|0|0") & vbLf
    s = s & TX("targetActual|Hedef ve ger\u00E7ekle\u015Fen|Hedef ve k\u0131yas|xnum2|T|0|0") & vbLf
    s = s & TX("deltaWf|Fark \u015Felalesi|Hedef ve k\u0131yas|xnum2|T|0|1") & vbLf
    s = s & TX("arrow|\u00D6nce ve sonra oku|Hedef ve k\u0131yas|xnum2|T|0|1") & vbLf
    s = s & TX("stepDelta|Kademeli fark|\u00C7izgi ve alan|d|T|0|1") & vbLf
    s = s & TX("forecast|Tahmin konisi|\u00C7izgi ve alan|d|T|0|1") & vbLf
    s = s & TX("control|Kontrol grafi\u011Fi|\u00C7izgi ve alan|d|T|0|1") & vbLf
    s = s & TX("roll12|12 d\u00F6nem kayan toplam|\u00C7izgi ve alan|d|T|0|1") & vbLf
    s = s & TX("bump|S\u0131ralama de\u011Fi\u015Fimi|\u00C7izgi ve alan|dx2|T|0|1") & vbLf
    s = s & TX("smallMult|K\u00FC\u00E7\u00FCk \u00E7oklu grafikler|\u00C7izgi ve alan|dx2|T|0|1") & vbLf
    s = s & TX("genCard|Cinsiyet oran kart\u0131|\u0130nsan kaynaklar\u0131|gen|T|0|0") & vbLf
    s = s & TX("genPicto|Piktogram cinsiyet|\u0130nsan kaynaklar\u0131|gen|T|0|0") & vbLf
    s = s & TX("genAge|Cinsiyet ve ya\u015F|\u0130nsan kaynaklar\u0131|gennum|T|0|0") & vbLf
    s = s & TX("kpiRing|Halka ilerleme kart\u0131|KPI|num2g|T|0|0") & vbLf
    s = s & TX("kpiSeg|B\u00F6l\u00FCml\u00FC hedef|KPI|num2g|T|0|0") & vbLf
    s = s & TX("kpiDuo|\u0130kili kar\u015F\u0131la\u015Ft\u0131rma|KPI|num2g|T|0|0") & vbLf
    s = s & TX("kpiBars|KPI ve mini s\u00FCtunlar|KPI|y|T|0|0") & vbLf
    s = s & TX("kpiBelow|De\u011Fer alt\u0131 mini s\u00FCtunlar|KPI|y|T|0|0") & vbLf
    s = s & TX("kpiArea|Alan trendi kart\u0131|KPI|y|T|0|0") & vbLf
    s = s & TX("kpiGauge|Gauge hedefi kart\u0131|KPI|num2g|T|0|0") & vbLf
    s = s & TX("mapTR|T\u00FCrkiye il ve b\u00F6lge haritas\u0131|Harita|gmap|T|0|1") & vbLf
    s = s & TX("world|D\u00FCnya haritas\u0131|Harita|gmap|T|0|1") & vbLf
    s = s & TX("mapEU|Avrupa haritas\u0131|Harita|gmap|T|0|1") & vbLf
    s = s & TX("mapUS|ABD haritas\u0131|Harita|gmap|T|0|1") & vbLf
    s = s & TX("mapDE|Almanya haritas\u0131|Harita|gmap|T|0|1") & vbLf
    s = s & TX("mapFR|Fransa haritas\u0131|Harita|gmap|T|0|1") & vbLf
    s = s & TX("mapGB|Birle\u015Fik Krall\u0131k haritas\u0131|Harita|gmap|T|0|1") & vbLf
    s = s & TX("mapCA|Kanada haritas\u0131|Harita|gmap|T|0|1") & vbLf
    s = s & TX("mapAU|Avustralya haritas\u0131|Harita|gmap|T|0|1") & vbLf
    s = s & TX("mapBR|Brezilya haritas\u0131|Harita|gmap|T|0|1") & vbLf
    s = s & TX("mapIN|Hindistan haritas\u0131|Harita|gmap|T|0|1") & vbLf
    s = s & TX("mapMX|Meksika haritas\u0131|Harita|gmap|T|0|1") & vbLf
    s = s & TX("mapES|\u0130spanya haritas\u0131|Harita|gmap|T|0|1") & vbLf
    s = s & TX("mapIT|\u0130talya haritas\u0131|Harita|gmap|T|0|1") & vbLf
    s = s & TX("mapJP|Japonya haritas\u0131|Harita|gmap|T|0|1") & vbLf
    K2Catalog = Split(Left$(s, Len(s) - 1), vbLf)
End Function


Private Function KatalogCommands() As Variant
    KatalogCommands = Array("K_x|x")
End Function


Private Function KatalogGroups() As Variant
    KatalogGroups = Array("x|0|0")
End Function


Public Function MapData(ByVal id As String) As String
End Function


Public Function IlRegion(ByVal f As String) As String
End Function

Public Function GenderSide(ByVal s As String) As String
    Select Case FoldTr(Trim$(s))
        Case "kadin", "k", "female", "f", "bayan", "kiz": GenderSide = "F"
        Case "erkek", "e", "male", "m", "bay": GenderSide = "M"
    End Select
End Function


Private Function GenderColumn(ByVal c As Long, ByRef fl As String, ByRef ml As String) As Boolean
    Dim p As Variant, i As Long, g As String, isLong As Boolean
    If mPKind(c) <> K_CAT Or mPUniq(c) < 2 Or mPUniq(c) > 3 Then Exit Function
    p = Split(mPVals(c), vbLf)
    For i = 0 To UBound(p)
        If Len(p(i)) > 0 Then
            g = GenderSide(CStr(p(i)))
            If g = "F" Then
                fl = p(i)
                If Len(p(i)) > 1 Then isLong = True
            ElseIf g = "M" Then
                ml = p(i)
                If Len(p(i)) > 1 Then isLong = True
            End If
        End If
    Next i
    If Len(fl) = 0 Or Len(ml) = 0 Then Exit Function
    GenderColumn = isLong Or InStr(FoldTr(mPNames(c)), "cinsiyet") > 0 Or InStr(FoldTr(mPNames(c)), "gender") > 0
End Function


Private Function FirstGenderCol(ByRef fl As String, ByRef ml As String) As Long
    Dim c As Long
    For c = 1 To mPN
        fl = ""
        ml = ""
        If GenderColumn(c, fl, ml) Then
            FirstGenderCol = c
            Exit Function
        End If
    Next c
End Function


Public Function MapHeader(ByVal id As String, ByRef w As Long, ByRef h As Long) As Variant
    Dim d As String, p As Long, q As Long
    d = MapData(id)
    If Len(d) = 0 Then
        MapHeader = Array()
        Exit Function
    End If
    p = InStr(d, "|")
    q = InStr(p + 1, d, vbLf)
    w = CLng(Left$(d, p - 1))
    h = CLng(Mid$(d, p + 1, q - p - 1))
    MapHeader = Split(Mid$(d, q + 1), vbLf)
End Function


Public Function SynCached(ByVal nm As String) As String
    Dim p As Long, k As Long
    If Len(nm) = 0 Then Exit Function
    p = InStr(mSynNames, vbLf & nm & vbTab)
    If p > 0 Then
        k = CLng(Mid$(mSynNames, p + Len(nm) + 2, InStr(p + Len(nm) + 2, mSynNames, vbLf) - p - Len(nm) - 2))
        SynCached = mSynVals(k)
        Exit Function
    End If
    If mSynN = 0 Then
        ReDim mSynVals(1 To 512)
        mSynNames = vbLf
    End If
    If mSynN >= 512 Then
        SynCached = SynonymsOf(nm)
        Exit Function
    End If
    mSynN = mSynN + 1
    mSynVals(mSynN) = SynonymsOf(nm)
    mSynNames = mSynNames & nm & vbTab & mSynN & vbLf
    SynCached = mSynVals(mSynN)
End Function


Public Function MapFoldNames(ByVal id As String) As String
    Dim lines As Variant, i As Long, w As Long, h As Long, a As Variant, j As Long, s As String, pos As Long
    pos = InStr(mFoldIds, "|" & id & ":")
    If pos > 0 Then
        MapFoldNames = mFoldVals(CLng(Mid$(mFoldIds, pos + Len(id) + 2, InStr(pos + 1, mFoldIds & "|", "|") - pos - Len(id) - 2)))
        Exit Function
    End If
    lines = MapHeader(id, w, h)
    s = "|"
    For i = 0 To UBound(lines)
        a = Split(Left$(lines(i), InStr(lines(i), "|") - 1), "/")
        For j = 0 To UBound(a)
            s = s & FoldTr(CStr(a(j))) & "|"
        Next j
    Next i
    MapFoldNames = s
    j = 0
    If Len(mFoldIds) > 0 Then j = UBound(Split(mFoldIds, "|"))
    If j < 19 Then
        mFoldVals(j + 1) = s
        mFoldIds = mFoldIds & "|" & id & ":" & (j + 1)
    End If
End Function


Public Function GeoFitShare(ByVal joined As String, ByVal id As String) As Double
    Dim p As Variant, i As Long, n As Long, hit As Long, list As String
    list = MapFoldNames(id)
    p = Split(joined, vbLf)
    For i = 0 To UBound(p)
        If Len(p(i)) > 0 Then
            n = n + 1
            If InStr(list, "|" & FoldTr(CStr(p(i))) & "|") > 0 Then hit = hit + 1
        End If
    Next i
    If n >= 2 And hit >= 2 Then GeoFitShare = hit / n
End Function


Private Function K2MapId(ByVal k As String) As String
    Select Case k
        Case "mapTR", "mapBub": K2MapId = "tr"
        Case "world": K2MapId = "world"
        Case Else: K2MapId = LCase$(Mid$(k, 4))
    End Select
End Function

Private Function K2IsGeo(ByVal k As String) As Boolean
    K2IsGeo = (k = "world" Or k = "mapBub" Or (Left$(k, 3) = "map" And Len(k) = 5))
End Function


' Tek satirda yazilabilen basit formuller menude gosterilmez. Eski senaryolar calissin diye kodda durur.
Public Function CmdHidden(ByVal cmd As String) As Boolean
    Dim s As String
    s = "|F_Toplam|F_Ortalama|F_Say|F_DoluSay|F_Mak|F_Min|F_Kirp|F_Birlestir|F_Buyuk|F_Kucuk|F_Yazim|F_Soldan|F_Sagdan|F_Parcaal|F_Uzunluk|F_SayiyaCevir|F_Yil|F_Ay|F_Gun|F_BugunFark|F_TarihFarki|F_Yuvarla|F_Pay|F_YuzdeDegisim|F_Sira|F_YurumeToplam|F_Temizle|F_YerineKoy|F_YinelenenSay|F_EsitMi|F_Ceyrek|F_Hafta|F_HaftaGunu|F_AySonu|F_AyEkle|F_IsGunu|"
    s = s & "F_Mutlak|F_Tamsayi|F_YukariYuvarla|F_AsagiYuvarla|F_Mod|F_ArtiYuzde|F_Medyan|F_S"
    s = s & "tdSapma|F_AltToplam|F_Bul|F_IlkKelime|F_BosMu|F_SayiMi|F_Arada|F_IkiSutun|F_Sati"
    s = s & "rHesap|F_Karekok|F_Kuvvet|F_Tavan|F_Taban|F_YilAy|F_IsGunuEkle|F_TarihYap|F_Yas|"
    s = s & "F_Kur|F_KdvDahil|F_KdvHaric|F_Taksit|F_EnCok|F_Varyans|F_Ceyrek1|F_Ceyrek3|"
    s = s & "F_CumleDuzeni|F_BasaSona|F_Iceriyor|F_TarihKontrol|F_YilCeyrek|F_AyBasi|F_OncekiFark|F_Olcekle|F_EnBuyugeOran|F_GrupSay|F_AralikGrubu|F_Oran|"
    ' Excel'in kendisinin tek adimda yaptigi isler menude tekrar verilmez (Ozel Git, kosullu bicim, tablo bicimi, PDF, izleme oklari,
    ' baglantilari duzenle, deger olarak yapistir, Excel'in hazir grafik turleri). Kod duruyor; eski senaryolar calisir.
    s = s & "X_YinelenenVurgula|X_BenzersizVurgula|X_BenzersizListe|X_SatirRenklendir|X_FormulluSec|X_SabitSec|X_BosSec|X_GorunurSec|X_GizliSayfalarAc|X_Madde|X_PdfAktar|"
    s = s & "X_OncuIz|X_ArdilIz|X_IzTemizle|X_FormulGoster|X_OtoSigdir|X_TabloBicim|X_OnayKutusu|X_AcilirListe|X_DisBaglanti|X_BaglantiKir|X_Dongusel|F_DegereCevir|"
    s = s & "K_line|K_bar|K_column|K_pie|K_donut|K_area|K_scatter|K_stackC|K_stack100C|K_stackB|K_stack100B|K_cluster|K_lineMark|K_lineStack|K_area100|K_multiLine|"
    s = s & "K_treemap|K_sunburst|K_funnel|K_waterfall|K_hist|K_box|K_bubble|K_radar|K_radarFill|K_pareto|K_combo|K_scatterL|"
    CmdHidden = (InStr(s, "|" & cmd & "|") > 0)
End Function


Public Function VisibleInRange(ByVal items As Variant, ByVal first As Long, ByVal last As Long) As Variant
    Dim out() As Long, n As Long, i As Long
    ReDim out(0 To last - first + 1)
    For i = first To last
        If Not CmdHidden(CStr(Split(items(i), "|")(0))) Then
            n = n + 1
            out(n) = i
        End If
    Next i
    out(0) = n
    VisibleInRange = out
End Function


Public Function VisibleCommandCount() As Long
    Dim gr As Variant, items As Variant, k As Long, g As Variant
    gr = MenuGroups()
    items = CommandList()
    For k = 0 To UBound(gr)
        g = Split(gr(k), "|")
        VisibleCommandCount = VisibleCommandCount + VisibleInRange(items, CLng(g(1)), CLng(g(2)))(0)
    Next k
End Function


' ---------- Kolay kullanim: otomatik sutun secimi ----------

Public Function CommandMatches(ByVal query As String, ByRef found() As String) As Long
    Dim items As Variant, gr As Variant, k As Long, g As Variant, vis As Variant, i As Long, p As Variant, hay As String, toks As Variant, t As Long, ok As Boolean, n As Long, seen As String
    items = CommandList()
    gr = MenuGroups()
    toks = Split(FoldTr(Trim$(query)), " ")
    ReDim found(1 To UBound(items) + 1)
    For k = 0 To UBound(gr)
        g = Split(gr(k), "|")
        vis = VisibleInRange(items, CLng(g(1)), CLng(g(2)))
        For i = 1 To vis(0)
            p = Split(items(vis(i)), "|")
            hay = " " & FoldTr(p(1) & " " & p(UBound(p)) & " " & DisplayGroup(CStr(g(0))) & " " & LX(DisplayGroup(CStr(g(0)))) & " " & CmdAlias(CStr(p(0))))
            ok = True
            For t = 0 To UBound(toks)
                If Len(toks(t)) > 0 Then
                    If InStr(hay, " " & toks(t)) = 0 And InStr(hay, toks(t)) = 0 Then ok = False
                End If
            Next t
            If ok And InStr(seen, "|" & p(0) & "|") = 0 Then
                seen = seen & "|" & p(0) & "|"
                n = n + 1
                found(n) = items(vis(i))
            End If
        Next i
    Next k
    ' Menude gizli tutulan formul komutlari da baska adlariyla (CmdAlias) araninca bulunur
    For k = 0 To UBound(gr)
        g = Split(gr(k), "|")
        For i = CLng(g(1)) To CLng(g(2))
            p = Split(items(i), "|")
            If CmdHidden(CStr(p(0))) And Len(CmdAlias(CStr(p(0)))) > 0 Then
                hay = " " & FoldTr(p(1) & " " & p(UBound(p)) & " " & CmdAlias(CStr(p(0))))
                ok = True
                For t = 0 To UBound(toks)
                    If Len(toks(t)) > 0 Then
                        If InStr(hay, toks(t)) = 0 Then ok = False
                    End If
                Next t
                If ok And InStr(seen, "|" & p(0) & "|") = 0 Then
                    seen = seen & "|" & p(0) & "|"
                    n = n + 1
                    found(n) = items(i)
                End If
            End If
        Next i
    Next k
    CommandMatches = n
End Function


Public Function DisplayGroup(ByVal g As String) As String
    Select Case g
        Case "Arama: ek": DisplayGroup = LX(TX("Arama ve ko\u015Fullu hesap"))
        Case TX("Mant\u0131k: ek"): DisplayGroup = LX(TX("Mant\u0131k"))
        Case "Metin: ek", TX("Metin: kelime ve i\u015Faret"): DisplayGroup = LX("Metin")
        Case "Tarih: ek", TX("Tarih: ad ve i\u015F g\u00FCn\u00FC"), TX("Tarih: ara\u00E7lar"): DisplayGroup = LX("Tarih")
        Case TX("Say\u0131"), TX("Say\u0131: ek"), TX("Say\u0131: s\u00FCtun hesab\u0131"), TX("\u0130statistik sat\u0131r\u0131"), TX("\u0130statistik ve s\u00FCtun hesab\u0131"): DisplayGroup = LX(TX("Say\u0131 ve istatistik"))
        Case TX("Toplam sat\u0131r\u0131"), TX("Toplam sat\u0131r\u0131: ek"): DisplayGroup = LX(TX("Say\u0131 ve istatistik"))
        Case TX("Form\u00FCl denetimi"), TX("Form\u00FCl denetimi: ek"): DisplayGroup = LX(TX("Denetim ara\u00E7lar\u0131"))
        Case TX("Form\u00FCl denetimi: vurgula"): DisplayGroup = LX("Vurgula")
        Case TX("Form\u00FCl denetimi: liste"): DisplayGroup = LX(TX("Listele ve \u00F6zetle"))
        Case "Pratik: ek", TX("H\u0131zl\u0131"): DisplayGroup = LX("Pratik")
        Case TX("Temizleme (se\u00E7im)"), TX("Temizle ve ay\u0131kla: ek"): DisplayGroup = LX("Temizleme")
        Case TX("Kar\u015F\u0131la\u015Ft\u0131rma ve renk"): DisplayGroup = LX(TX("Kar\u015F\u0131la\u015Ft\u0131r"))
        Case TX("\u00D6zet ve d\u00F6n\u00FC\u015Ft\u00FCrme"), TX("Birle\u015Ftir ve \u00F6zetle"): DisplayGroup = TX("Birle\u015Ftir ve \u00F6zetle")
        Case TX("Ay\u0131klama ve maskeleme"): DisplayGroup = LX(TX("Ay\u0131kla ve maskele"))
        Case Else: DisplayGroup = g
    End Select
End Function


' Gorunur komut iceren gruplar birlesmis halde: "Ad|i,j,k"
Public Function MergedGroups() As Variant
    Dim gr As Variant, items As Variant, k As Long, g As Variant, vis As Variant, i As Long, names() As String, lists() As String, n As Long, j As Long, nm As String, idx As Long, out() As String
    gr = MenuGroups()
    items = CommandList()
    ReDim names(1 To UBound(gr) + 1)
    ReDim lists(1 To UBound(gr) + 1)
    For k = 0 To UBound(gr)
        g = Split(gr(k), "|")
        vis = VisibleInRange(items, CLng(g(1)), CLng(g(2)))
        If vis(0) > 0 Then
            nm = DisplayGroup(CStr(g(0)))
            idx = 0
            For j = 1 To n
                If names(j) = nm Then idx = j
            Next j
            If idx = 0 Then
                n = n + 1
                idx = n
                names(idx) = nm
            End If
            For i = 1 To vis(0)
                lists(idx) = lists(idx) & IIf(Len(lists(idx)) > 0, ",", "") & vis(i)
            Next i
        End If
    Next k
    ReDim out(0 To n - 1)
    For j = 1 To n
        out(j - 1) = names(j) & "|" & lists(j)
    Next j
    MergedGroups = out
End Function



' Baska eklentilerde ya da gunluk dilde kullanilan adlar: aramada bunlarla da bulunur
Private Function CapEval(ByVal f As String) As Double
    Dim v As Variant
    CapEval = -999
    On Error Resume Next
    v = Application.Evaluate(f)
    If Err.Number <> 0 Then Err.Clear: Exit Function
    If IsArray(v) Then Exit Function
    If IsError(v) Then Exit Function
    If VarType(v) = vbBoolean Then
        If v Then CapEval = 1 Else CapEval = 0
    ElseIf IsNumeric(v) Then
        CapEval = CDbl(v)
    End If
End Function


' "dyn": BENZERSIZ/FILTRE (Excel 2021+), "lam": LAMBDA (Excel 2024 ve 365), "rgx": REGEX (Excel 365)
Public Function FxCap(ByVal what As String) As Boolean
    If Not mCapDone Then
        mCapDyn = (CapEval("=ROWS(UNIQUE({1;1;2}))") = 2)
        If mCapDyn Then mCapLam = (CapEval("=LAMBDA(x,x+1)(1)") = 2)
        If mCapLam Then mCapRgx = (CapEval("=IF(REGEXTEST(""ab1"",""[0-9]""),1,0)") = 1)
        mCapDone = True
    End If
    Select Case what
        Case "dyn": FxCap = mCapDyn
        Case "lam": FxCap = mCapLam
        Case "rgx": FxCap = mCapRgx
    End Select
End Function


Public Function OldExcelMode() As Boolean
    Dim s As String
    On Error Resume Next
    s = GetSetting("Otopano", "Ayar", "EskiExcel", "0")
    OldExcelMode = (s = "1")
End Function


' Yeni fonksiyon yalniz bu Excel'de calisiyorsa ve eski Excel modu kapaliysa kullanilir
Public Function UseModern(ByVal what As String) As Boolean
    If OldExcelMode() Then Exit Function
    UseModern = FxCap(what)
End Function


Private Function YesNoTr(ByVal b As Boolean) As String
    If b Then YesNoTr = "var" Else YesNoTr = "yok"
End Function


Public Sub X_ExcelSurumu()
    Dim s As String, onNow As Boolean
    On Error GoTo Fail
    onNow = OldExcelMode()
    s = LX("Bu Excel'de:") & vbCrLf & _
        LX(TX("  Ta\u015Fan diziler (BENZERS\u0130Z, F\u0130LTRE): ")) & YesNoTr(FxCap("dyn")) & vbCrLf & _
        LX(TX("  LAMBDA ve =OTO. form\u00FCl paketi: ")) & YesNoTr(FxCap("lam")) & vbCrLf & _
        LX(TX("  Desen fonksiyonlar\u0131 (REGEX): ")) & YesNoTr(FxCap("rgx")) & vbCrLf & vbCrLf
    If FxCap("dyn") Then
        s = s & LX(TX("Eski Excel modu \u015Fu an ")) & IIf(onNow, LX(TX("A\u00C7IK")), "KAPALI") & "." & vbCrLf & _
            LX(TX("A\u00E7\u0131kken Otopano yaln\u0131z Excel 2010'da da \u00E7al\u0131\u015Fan form\u00FCller yazar. Dosyay\u0131 eski Excel kullananlarla payla\u015Facaksan a\u00E7.")) & vbCrLf & vbCrLf & _
            IIf(onNow, LX(TX("Kapatay\u0131m m\u0131?")), LX(TX("A\u00E7ay\u0131m m\u0131?")))
        If AskYesUI(s) Then
            On Error Resume Next
            SaveSetting "Otopano", "Ayar", "EskiExcel", IIf(onNow, "0", "1")
            On Error GoTo Fail
            Say LX("Eski Excel modu ") & IIf(onNow, LX(TX("kapand\u0131.")), LX(TX("a\u00E7\u0131ld\u0131.")))
        End If
    Else
        Say s & LX(TX("Otopano bu Excel'de b\u00FCt\u00FCn komutlar\u0131 klasik form\u00FCllerle \u00E7al\u0131\u015Ft\u0131r\u0131r. Yapman gereken bir \u015Fey yok."))
    End If
    Exit Sub
Fail:
    Oops
End Sub


' ---------- Formul paketi ----------

Private Function LamIndex(ByVal d As Variant, ByVal nm As String) As Long
    Dim i As Long
    For i = LBound(d) To UBound(d)
        If d(i)(0) = nm Then LamIndex = i: Exit Function
    Next i
End Function


Public Function LamNeed(ByVal f As String) As String
    If InStr(1, f, "REGEX", vbTextCompare) > 0 Then LamNeed = "rgx" Else LamNeed = "lam"
End Function


' Komutlarin hucreye yazdigi canli formul: =LAMBDA(metin,GOVDE) -> LET(metin,{x},GOVDE)
Public Function LamInlineFormula(ByVal fn As String) As String
    Dim nm As String, d As Variant, i As Long, f As String, head As String
    Select Case fn
        Case "email": nm = "OTO.EPOSTA"
        Case "phone": nm = "OTO.TELEFON"
        Case "url": nm = "OTO.LINK"
        Case "number": nm = "OTO.SAYI"
    End Select
    If Len(nm) = 0 Then Exit Function
    d = LamDefs()
    i = LamIndex(d, nm)
    If i = 0 Then Exit Function
    f = d(i)(2)
    head = "=LAMBDA(metin,"
    If Left$(f, Len(head)) <> head Then Exit Function
    LamInlineFormula = "LET(metin,{x}," & Mid$(f, Len(head) + 1)
End Function


Private Function LamTokOk(ByVal x As Variant, ByVal tok As String) As Boolean
    If IsError(x) Then Exit Function
    If IsEmpty(x) Then LamTokOk = (tok = ""): Exit Function
    Select Case VarType(x)
        Case vbBoolean
            LamTokOk = (tok = IIf(x, "TRUE", "FALSE"))
        Case vbString
            LamTokOk = (CStr(x) = tok)
        Case vbDouble, vbSingle, vbLong, vbInteger, vbCurrency, vbDate, vbDecimal
            If Len(tok) = 0 Then Exit Function
            If InStr("-0123456789.", Left$(tok, 1)) = 0 Then Exit Function
            LamTokOk = (Abs(CDbl(x) - Val(tok)) < 0.000001)
    End Select
End Function


' Beklenen: satirlar ";" sutunlar "," ile
Public Function LamSame(ByVal v As Variant, ByVal expect As String) As Boolean
    Dim rows As Variant, cells As Variant, i As Long, j As Long, r0 As Long, c0 As Long, nR As Long, nC As Long, two As Boolean
    If Not IsArray(v) Then
        LamSame = LamTokOk(v, expect)
        Exit Function
    End If
    rows = Split(expect, ";")
    r0 = LBound(v, 1)
    two = True
    On Error Resume Next
    c0 = LBound(v, 2)
    If Err.Number <> 0 Then two = False: Err.Clear
    On Error GoTo 0
    If two Then
        nR = UBound(v, 1) - r0 + 1
        nC = UBound(v, 2) - c0 + 1
    Else
        nR = 1
        nC = UBound(v, 1) - r0 + 1
    End If
    If nR <> UBound(rows) + 1 Then Exit Function
    For i = 0 To nR - 1
        cells = Split(rows(i), ",")
        If UBound(cells) + 1 <> nC Then Exit Function
        For j = 0 To nC - 1
            If two Then
                If Not LamTokOk(v(r0 + i, c0 + j), cells(j)) Then Exit Function
            Else
                If Not LamTokOk(v(r0 + j), cells(j)) Then Exit Function
            End If
        Next j
    Next i
    LamSame = True
End Function


Private Sub LamWriteSample(ByVal ws As Object)
    Dim s As Variant, i As Long, j As Long
    s = LamSample()
    For i = LBound(s) To UBound(s)
        For j = 0 To UBound(s(i))
            If Len(CStr(s(i)(j))) > 0 Then ws.Cells(i, j + 1).Value = s(i)(j)
        Next j
    Next i
    ws.Range("C2:C" & UBound(s)).NumberFormat = "dd.mm.yyyy"
    ws.Range("A1:F1").Font.Bold = True
End Sub


' Paketi kitaba ekler, Excel'de tek tek sinar, calismayani siler. Donus: kurulan sayi.
Public Function LamInstall(ByVal wb As Object, ByVal testWs As Object, ByRef okList As String, ByRef badList As String, ByRef skipList As String) As Long
    Dim d As Variant, i As Long, nm As String, ws As Object, tmp As Boolean, v As Variant, n As Long, ok As Boolean, nmObj As Object
    d = LamDefs()
    For i = LBound(d) To UBound(d)
        nm = d(i)(0)
        If Not FxCap(LamNeed(d(i)(2))) Then
            skipList = skipList & nm & " "
        Else
            On Error Resume Next
            wb.Names.Add Name:=nm, RefersTo:=d(i)(2)
            If Err.Number <> 0 Then
                Err.Clear
                badList = badList & nm & " "
            Else
                Set nmObj = wb.Names(nm)
                nmObj.Comment = Left$(d(i)(3) & " (" & d(i)(1) & ")", 255)
                Err.Clear
            End If
            On Error GoTo 0
        End If
    Next i
    ' Kendi kendini sina
    If testWs Is Nothing Then
        Set ws = wb.Worksheets.Add
        tmp = True
        LamWriteSample ws
    Else
        Set ws = testWs
    End If
    For i = LBound(d) To UBound(d)
        nm = d(i)(0)
        If InStr(" " & skipList & badList, " " & nm & " ") = 0 Then
            ok = False
            On Error Resume Next
            v = ws.Evaluate("=" & d(i)(4))
            If Err.Number = 0 Then ok = LamSame(v, d(i)(5))
            Err.Clear
            If Not ok Then
                wb.Names(nm).Delete
                Err.Clear
                badList = badList & nm & " "
            Else
                n = n + 1
                If d(i)(6) <> TX("Yard\u0131mc\u0131") Then okList = okList & "=" & nm & "(" & d(i)(1) & ")" & vbCrLf
            End If
            On Error GoTo 0
        End If
    Next i
    If tmp Then
        Application.DisplayAlerts = False
        ws.Delete
        Application.DisplayAlerts = True
    End If
    LamInstall = n
End Function


Private Function LamReport(ByVal n As Long, ByVal okList As String, ByVal badList As String, ByVal skipList As String) As String
    Dim s As String
    s = n & LX(TX(" form\u00FCl eklendi. H\u00FCcreye =OTO. yaz\u0131nca liste a\u00E7\u0131l\u0131r.")) & vbCrLf & vbCrLf & okList
    If Len(skipList) > 0 Then s = s & vbCrLf & LX(TX("Bu Excel'de olmayan \u00F6zellik gerektirdi\u011Fi i\u00E7in eklenmedi (Excel 365 gerekir): ")) & Trim$(skipList) & vbCrLf
    If Len(badList) > 0 Then s = s & vbCrLf & LX(TX("S\u0131namada \u00E7al\u0131\u015Fmad\u0131\u011F\u0131 i\u00E7in kald\u0131r\u0131ld\u0131: ")) & Trim$(badList) & vbCrLf & LX(TX("Bu adlar\u0131 bana iletirsen d\u00FCzeltirim.")) & vbCrLf
    LamReport = s
End Function


Private Function LamNoLambdaText() As String
    LamNoLambdaText = LX(TX("Bu Excel s\u00FCr\u00FCm\u00FCnde LAMBDA yok (Excel 2024 veya Microsoft 365 gerekir).")) & vbCrLf & vbCrLf & _
        LX(TX("Ayn\u0131 i\u015Fleri Otopano men\u00FCs\u00FCndeki komutlar yapar:")) & vbCrLf & _
        LX(TX("  E-posta, telefon, say\u0131 ay\u0131kla, maskele: Ay\u0131kla ve maskele")) & vbCrLf & _
        LX(TX("  T\u00FCrk\u00E7e b\u00FCy\u00FCk/k\u00FC\u00E7\u00FCk harf, say\u0131y\u0131 yaz\u0131yla: Metin ve Say\u0131 men\u00FCleri")) & vbCrLf & _
        LX(TX("  Grup \u00F6zeti, ABC, \u00E7apraz tablo: Birle\u015Ftir ve \u00F6zetle, Raporlar")) & vbCrLf & _
        LX(TX("  Tekrarlar ve iki liste fark\u0131: Kar\u015F\u0131la\u015Ft\u0131r, E\u015Fle\u015Fme kontrol\u00FC"))
End Function


Private Function NewFxTable() As Variant
    NewFxTable = Array("IFS|2019", "SWITCH|2019", "MAXIFS|2019", "MINIFS|2019", "CONCAT|2019", "TEXTJOIN|2019", _
        "XLOOKUP|2021", "XMATCH|2021", "FILTER|2021", "UNIQUE|2021", "SORT|2021", "SORTBY|2021", "SEQUENCE|2021", "RANDARRAY|2021", "LET|2021", _
        "LAMBDA|2024", "MAP|2024", "REDUCE|2024", "SCAN|2024", "MAKEARRAY|2024", "BYROW|2024", "BYCOL|2024", "ISOMITTED|2024", _
        "TEXTSPLIT|2024", "TEXTBEFORE|2024", "TEXTAFTER|2024", "VSTACK|2024", "HSTACK|2024", "TAKE|2024", "DROP|2024", "CHOOSECOLS|2024", "CHOOSEROWS|2024", _
        "TOCOL|2024", "TOROW|2024", "WRAPROWS|2024", "WRAPCOLS|2024", "EXPAND|2024", "IMAGE|2024", "VALUETOTEXT|2024", "ARRAYTOTEXT|2024", _
        "REGEXTEST|365", "REGEXEXTRACT|365", "REGEXREPLACE|365", "GROUPBY|365", "PIVOTBY|365", "PERCENTOF|365", "TRIMRANGE|365", "TRANSLATE|365", "DETECTLANGUAGE|365", "COPILOT|365", "PY|365")
End Function


Private Function VerRank(ByVal v As String) As Long
    Select Case v
        Case "2019": VerRank = 1
        Case "2021": VerRank = 2
        Case "2024": VerRank = 3
        Case "365": VerRank = 4
    End Select
End Function


' Formuldeki yeni fonksiyonlar: "2021:FILTER,UNIQUE" gibi; en yuksek surum minVer'e
Public Function NewFxIn(ByVal f As String, ByRef minVer As String) As String
    Dim t As Variant, i As Long, p As Variant, u As String, k As Long, ch As String, found As String, ok As Boolean
    minVer = ""
    u = UCase$(f)
    u = Replace(u, "_XLFN._XLWS.", "")
    u = Replace(u, "_XLFN.", "")
    u = Replace(u, "_XLPM.", "")
    t = NewFxTable()
    For i = 0 To UBound(t)
        p = Split(t(i), "|")
        k = InStr(u, p(0) & "(")
        Do While k > 0
            ok = True
            If k > 1 Then
                ch = Mid$(u, k - 1, 1)
                If (ch >= "A" And ch <= "Z") Or (ch >= "0" And ch <= "9") Or ch = "." Or ch = "_" Then ok = False
            End If
            If ok Then
                found = found & p(0) & ","
                If VerRank(p(1)) > VerRank(minVer) Then minVer = p(1)
                Exit Do
            End If
            k = InStr(k + 1, u, p(0) & "(")
        Loop
    Next i
    If InStr(u, "OTO.") > 0 Then
        found = found & LX("OTO. paketi,")
        If VerRank("2024") > VerRank(minVer) Then minVer = "2024"
    End If
    If Len(found) > 0 Then NewFxIn = Left$(found, Len(found) - 1)
End Function


Private Function CellSpills(ByVal c As Object) As Boolean
    On Error Resume Next
    CellSpills = c.HasSpill
    Err.Clear
End Function


Public Sub X_EskiExcelDenetimi()
    Dim wb As Object, ws As Object, rep As Object, rng As Object, c As Object, f As String, fx As String, mv As String, r As Long, nA As Long, nm As Object, s As String, total As Long, q As Variant, one As String
    Dim cnt(1 To 4) As Long
    Dim addrs() As String
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    If wb Is Nothing Then Exit Sub
    ReDim addrs(1 To 100)
    For Each ws In wb.Worksheets
        If ws.Name <> "Eski Excel denetimi" Then
            Set rng = Nothing
            On Error Resume Next
            Set rng = ws.UsedRange.SpecialCells(-4123)
            Err.Clear
            On Error GoTo Fail
            If Not rng Is Nothing Then
                For Each c In rng.Cells
                    f = c.Formula
                    fx = NewFxIn(f, mv)
                    If Len(fx) = 0 Then
                        If CellSpills(c) Then
                            fx = LX(TX("ta\u015Fan dizi"))
                            mv = "2021"
                        End If
                    End If
                    If Len(fx) > 0 Then
                        nA = nA + 1
                        If nA > UBound(addrs) Then
                            ReDim Preserve addrs(1 To nA * 2)
                        End If
                        one = "" & ws.Name & "|" & c.Address(False, False) & "|" & mv & "|" & fx & "|" & f
                        addrs(nA) = one
                        cnt(VerRank(mv)) = cnt(VerRank(mv)) + 1
                    End If
                    If nA >= 5000 Then Exit For
                Next c
            End If
        End If
    Next ws
    For Each nm In wb.Names
        fx = NewFxIn(nm.RefersTo, mv)
        If Len(fx) > 0 Then s = s & nm.Name & " "
    Next nm
    If nA = 0 Then
        Say LX(TX("Bu kitapta eski Excel'de \u00E7al\u0131\u015Fmayacak form\u00FCl yok.")) & IIf(Len(s) > 0, vbCrLf & LX(TX("Yaln\u0131z \u015Fu adlar yeni fonksiyon i\u00E7eriyor (kullan\u0131lm\u0131yorsa sorun yok): ")) & Trim$(s), "")
        Exit Sub
    End If
    Set rep = NewReport("Eski Excel denetimi")
    rep.Range("A1:E1").Value = Array(LX("Sayfa"), LX(TX("H\u00FCcre")), LX("En az gereken Excel"), LX("Yeni fonksiyonlar"), LX(TX("Form\u00FCl")))
    rep.Range("A1:E1").Font.Bold = True
    For r = 1 To nA
        q = Split(addrs(r), "|", 5)
        rep.Cells(r + 1, 1).Value = "'" & q(0)
        rep.Cells(r + 1, 2).Value = "'" & q(1)
        rep.Hyperlinks.Add Anchor:=rep.Cells(r + 1, 2), Address:="", SubAddress:="'" & Replace(q(0), "'", "''") & "'!" & q(1), TextToDisplay:=q(1)
        rep.Cells(r + 1, 3).Value = "'" & IIf(q(2) = "365", "Microsoft 365", "Excel " & q(2))
        rep.Cells(r + 1, 4).Value = "'" & q(3)
        rep.Cells(r + 1, 5).Value = "'" & q(4)
    Next r
    rep.Columns("A:D").AutoFit
    rep.Columns("E").ColumnWidth = 70
    total = nA
    s = total & LX(TX(" h\u00FCcre yeni Excel fonksiyonu kullan\u0131yor:")) & vbCrLf & _
        LX(TX("  Excel 2016 ve \u00F6ncesinde bozulur: ")) & total & vbCrLf & _
        LX("  Excel 2019'da bozulur: ") & (total - cnt(1)) & vbCrLf & _
        LX("  Excel 2021'de bozulur: ") & (cnt(3) + cnt(4)) & vbCrLf & _
        LX("  Excel 2024'te bozulur: ") & cnt(4) & vbCrLf & vbCrLf & _
        LX(TX("Liste 'Eski Excel denetimi' sayfas\u0131nda.")) & vbCrLf & vbCrLf & _
        LX(TX("Eski Excel i\u00E7in bu h\u00FCcreleri de\u011Fere \u00E7evrilmi\u015F bir kopya olu\u015Fturay\u0131m m\u0131? As\u0131l dosyan de\u011Fi\u015Fmez."))
    If AskYesUI(s) Then OldExcelCopy wb, addrs, nA
    Exit Sub
Fail:
    Oops
End Sub


Private Sub OldExcelCopy(ByVal wb As Object, ByRef addrs() As String, ByVal nA As Long)
    Dim fold As String, bnm As String, fext As String, tmpPath As String, outPath As String, cpy As Object, i As Long, qq As Variant, cl As Object, spr As Object, vv As Variant, nmo As Object, mv As String, kk As Long, drp As String
    fold = wb.Path
    If Len(fold) = 0 Then fold = Application.DefaultFilePath
    bnm = wb.Name
    kk = InStrRev(bnm, ".")
    If kk > 0 Then
        fext = Mid$(bnm, kk)
        bnm = Left$(bnm, kk - 1)
    Else
        fext = ".xlsx"
    End If
    tmpPath = TempFolder() & "otopano_kopya" & Format$(Now, "hhmmss") & fext
    outPath = fold & Application.PathSeparator & bnm & " (eski Excel).xlsx"
    wb.SaveCopyAs tmpPath
    Set cpy = Application.Workbooks.Open(tmpPath, False)
    For i = 1 To nA
        qq = Split(addrs(i), "|", 5)
        Set cl = cpy.Worksheets(CStr(qq(0))).Range(CStr(qq(1)))
        If CellSpills(cl) Then
            Set spr = cl.SpillingToRange
            vv = spr.Value
            spr.Value = vv
        Else
            cl.Value = cl.Value
        End If
    Next i
    For i = cpy.Names.Count To 1 Step -1
        Set nmo = cpy.Names(i)
        If Len(NewFxIn(nmo.RefersTo, mv)) > 0 Then
            drp = drp & nmo.Name & " "
            nmo.Delete
        End If
    Next i
    Application.DisplayAlerts = False
    On Error Resume Next
    cpy.Worksheets("Eski Excel denetimi").Delete
    Err.Clear
    On Error GoTo 0
    cpy.SaveAs Filename:=outPath, FileFormat:=51
    Application.DisplayAlerts = True
    cpy.Close False
    On Error Resume Next
    Kill tmpPath
    On Error GoTo 0
    Say LX(TX("Eski Excel kopyas\u0131 haz\u0131r: ")) & outPath & vbCrLf & vbCrLf & nA & LX(TX(" h\u00FCcre de\u011Fere \u00E7evrildi; bu h\u00FCcreler art\u0131k kendili\u011Finden g\u00FCncellenmez.")) & IIf(Len(drp) > 0, vbCrLf & LX("Silinen adlar: ") & Trim$(drp), "")
End Sub


' URETILDI: lam/gen_lam.py (kaynak lam/lamdefs.py). Elle degistirme.

' Her kayit: ad, parametreler, formul, aciklama, ornek ifade, beklenen, kategori
Public Function LamDefs() As Variant
    Dim d(1 To 1) As Variant
    d(1) = Array("OTO.X", "", "=LAMBDA(metin,metin)", "", "", "", "")
    LamDefs = d
End Function


Public Function LamSample() As Variant
    Dim d(1 To 9) As Variant
    d(1) = Array(LX("Kategori"), "Tutar", LX("Tarih"), "Vardiya", "Liste2", TX("\u00D6l\u00E7\u00FCm"))
    d(2) = Array("Raf A", 100, 46037, TX("G\u00FCnd\u00FCz"), "Raf A", 10)
    d(3) = Array("Raf B", 50, 46042, "Gece", "Raf C", 12)
    d(4) = Array("Raf A", 30, 46056, "Gece", "", 11)
    d(5) = Array("Raf C", 15, 46063, TX("G\u00FCnd\u00FCz"), "", 13)
    d(6) = Array("Raf B", 5, 46082, TX("G\u00FCnd\u00FCz"), "", 100)
    d(7) = Array("Raf A", 70, 46086, "Gece", "", 12)
    d(8) = Array("Raf D", 20, 46101, TX("G\u00FCnd\u00FCz"), "", 11)
    d(9) = Array("Raf C", 10, 46024, "Gece", "", 12)
    LamSample = d
End Function

Private Function OzIsDim(ByVal c As Long) As Boolean
    OzIsDim = (mPKind(c) = K_CAT Or mPKind(c) = K_TEXT Or mPKind(c) = K_ID)
End Function


Private Function OzCol(ByVal c As Long) As Variant
    Dim rng As Object, v As Variant, out() As Variant, i As Long, n As Long
    n = mPLast - mPFirst + 1
    ReDim out(1 To n)
    Set rng = mPWs.Range(mPWs.Cells(mPFirst, mPCol1 + c - 1), mPWs.Cells(mPLast, mPCol1 + c - 1))
    If n = 1 Then
        out(1) = rng.Value
    Else
        v = rng.Value
        For i = 1 To n
            out(i) = v(i, 1)
        Next i
    End If
    OzCol = out
End Function


Private Function OzNum(ByVal v As Variant, ByRef x As Double) As Boolean
    If IsEmpty(v) Then Exit Function
    If IsError(v) Then Exit Function
    If VarType(v) = vbString Then Exit Function
    If VarType(v) = vbDate Then
        x = CDbl(v)
        OzNum = True
    ElseIf IsNumeric(v) Then
        x = CDbl(v)
        OzNum = True
    End If
End Function


Private Function OzKey(ByVal v As Variant) As String
    If IsEmpty(v) Or IsError(v) Then Exit Function
    ' ERROR, UNKNOWN, n/a gibi eksik deger isaretleri kirilimda ayri bir deger sayilmaz (tarayicidaki gibi)
    If VarType(v) = vbString Then
        If IsMissingToken(CStr(v)) Then Exit Function
    End If
    OzKey = CStr(v)
End Function


' ---------- Degerlerden rol ----------
' oSt(c, k): 1 adet, 2 toplam, 3 ortalama, 4 en kucuk, 5 en buyuk, 6 tam sayi payi, 7 yuvarlak (100'un kati) payi, 8 sayilar sayiya mi (1/0)
Private Sub OzPrep()
    Dim c As Long
    oRows = mPLast - mPFirst + 1
    ReDim oNV(1 To mPN)
    ReDim oSt(1 To mPN, 1 To 9)
    For c = 1 To mPN
        If mPKind(c) = K_NUM Or mPKind(c) = K_CAT Or mPKind(c) = K_DATE Then OzPrepCol c
    Next c
End Sub


' Her sutun kendi dizisini alir (dizi her cagrida yeni kurulur)
Private Sub OzPrepCol(ByVal c As Long)
    Dim v As Variant, i As Long, x As Double, n As Long, bad As Boolean, sm As Double, mn As Double, mx As Double, ni As Long, nr As Long, a() As Variant, ax As Double, sq As Double, sd As Double
    v = OzCol(c)
    ReDim a(1 To oRows)
    mn = 1E+300
    mx = -1E+300
    For i = 1 To oRows
        If OzNum(v(i), x) Then
            a(i) = x
            n = n + 1
            sm = sm + x
            sq = sq + x * x
            If x < mn Then mn = x
            If x > mx Then mx = x
            If x = Int(x) Then ni = ni + 1
            ax = Abs(x)
            If ax <> 0 Then
                If ax - Int(ax / 100) * 100 = 0 Then nr = nr + 1
            End If
        ElseIf Not IsEmpty(v(i)) Then
            If Len(Trim$(OzKey(v(i)))) > 0 Then bad = True
        End If
    Next i
    If Not bad And n > 0 Then
        oNV(c) = a
        oSt(c, 1) = n
        oSt(c, 2) = sm
        oSt(c, 3) = sm / n
        oSt(c, 4) = mn
        oSt(c, 5) = mx
        oSt(c, 6) = ni / n
        oSt(c, 7) = nr / n
        oSt(c, 8) = 1
        If n > 1 Then
            sd = (sq - n * (sm / n) * (sm / n)) / (n - 1)
            If sd < 0 Then sd = 0
            sd = Sqr(sd)
        End If
        If sm <> 0 Then oSt(c, 9) = sd / Abs(sm / n)
    End If
End Sub


Private Function OzFull2(ByVal x As Variant, ByVal y As Variant) As Boolean
    If IsEmpty(x) Or IsEmpty(y) Then Exit Function
    If VarType(x) = vbString Then
        If Len(x) = 0 Then Exit Function
    End If
    OzFull2 = True
End Function


Private Function OzFull3(ByVal x As Variant, ByVal y As Variant, ByVal z As Variant) As Boolean
    If IsEmpty(x) Or IsEmpty(y) Or IsEmpty(z) Then Exit Function
    OzFull3 = True
End Function


Private Function OzOk(ByVal c As Long) As Boolean
    If c < 1 Then Exit Function
    OzOk = (oSt(c, 8) = 1)
End Function


' Oran ya da yuzde gibi duran olcu: toplanmaz, ortalamasi alinir
Private Function OzRate(ByVal c As Long) As Boolean
    If Not OzOk(c) Then Exit Function
    If oSt(c, 4) < 0 Then Exit Function
    OzRate = ((oSt(c, 5) <= 1 And oSt(c, 6) < 0.9) Or (oSt(c, 5) <= 100 And oSt(c, 6) < 0.7))
End Function


' Toplaninca anlami kalmayan olculer (tarayicidaki NONADD_PREFIX ile ayni liste): baslik soyluyorsa ortalama alinir
Private Function OzNonAdd(ByVal c As Long) As Boolean
    Dim t As String, w As Variant
    If InStr(CStr(mPWs.Cells(mPFirst, mPCol1 + c - 1).NumberFormat), "%") > 0 Then
        OzNonAdd = True
        Exit Function
    End If
    t = DzWords(mPNames(c))
    For Each w In Array("oran", "rate", "ratio", "yuzde", "percent", LX("puan"), "skor", "score", "marj", "margin", "ortalama", "avg", "average", "mean", "sicaklik", "temp", "derece", "nps", "kidem", "tenure", "doluluk", "verim", "yas ", "age ")
        If InStr(t, " " & w) > 0 Then
            OzNonAdd = True
            Exit Function
        End If
    Next w
End Function


' Ana olcu olmaya en son aday: oran/puan gibi toplanmayanlar ve sureler
Private Function OzLate(ByVal c As Long) As Long
    Dim t As String, w As Variant
    If OzNonAdd(c) Then
        OzLate = 2
        Exit Function
    End If
    t = DzWords(mPNames(c))
    For Each w In Array("sure", "duration", "dk", "sn", "dakika", "saniye")
        If InStr(t, " " & w) > 0 Then OzLate = 1
    Next w
End Function


' Ortalamasi alinacak olcu: oran gibi ya da kesirli, pozitif ve dar dagilimli bir olcum (sure, sicaklik gibi)
Private Function OzMeanLike(ByVal c As Long) As Boolean
    If OzNonAdd(c) Then
        OzMeanLike = True
    ElseIf OzRate(c) Then
        OzMeanLike = True
    ElseIf OzOk(c) Then
        OzMeanLike = (oSt(c, 1) > 1 And oSt(c, 6) < 0.5 And oSt(c, 4) > 0 And oSt(c, 9) < 0.5)
    End If
End Function


Private Function OzAggOf(ByVal c As Long) As String
    If OzMeanLike(c) Then OzAggOf = "mean" Else OzAggOf = "sum"
End Function


Private Function OzCorr(ByVal a As Long, ByVal b As Long, ByRef r As Double) As Boolean
    Dim va As Variant, vb As Variant, i As Long, n As Long, x As Double, y As Double, sx As Double, sy As Double, sxx As Double, syy As Double, sxy As Double, dx As Double, dy As Double
    If Not OzOk(a) Or Not OzOk(b) Then Exit Function
    va = oNV(a)
    vb = oNV(b)
    For i = 1 To oRows
        If OzFull2(va(i), vb(i)) Then
            x = va(i)
            y = vb(i)
            n = n + 1
            sx = sx + x
            sy = sy + y
            sxx = sxx + x * x
            syy = syy + y * y
            sxy = sxy + x * y
        End If
    Next i
    If n < 3 Then Exit Function
    dx = sxx - sx * sx / n
    dy = syy - sy * sy / n
    If dx <= 0 Or dy <= 0 Then Exit Function
    r = (sxy - sx * sy / n) / Sqr(dx * dy)
    OzCorr = True
End Function


' Kirilimin ana olcuyu aciklama payi (gruplar arasi varyans / toplam varyans)
Private Function OzEta(ByVal d As Long, ByVal m As Long) As Double
    Dim kv As Variant, mv As Variant, keys As Object, cnt() As Double, sm() As Double, i As Long, n As Long, g As Long, idx As Long, key As String, x As Double, s As Double, ss As Double, mean As Double, tot As Double, bet As Double
    If Not OzOk(m) Then Exit Function
    kv = OzCol(d)
    mv = oNV(m)
    Set keys = NewSet()
    ReDim cnt(1 To 1)
    ReDim sm(1 To 1)
    For i = 1 To oRows
        key = OzKey(kv(i))
        If OzFull2(key, mv(i)) Then
            x = mv(i)
            n = n + 1
            s = s + x
            ss = ss + x * x
            idx = IndexGet(keys, key)
            If idx = 0 Then
                g = g + 1
                IndexPut keys, key, g
                ReDim Preserve cnt(1 To g)
                ReDim Preserve sm(1 To g)
                idx = g
            End If
            cnt(idx) = cnt(idx) + 1
            sm(idx) = sm(idx) + x
        End If
    Next i
    If n < 3 Or g < 2 Then Exit Function
    mean = s / n
    tot = ss - n * mean * mean
    If tot <= 0 Then Exit Function
    For i = 1 To g
        bet = bet + cnt(i) * (sm(i) / cnt(i) - mean) ^ 2
    Next i
    OzEta = bet / tot
End Function


' Ileri tarih payi: degerlerin ne kadari oteki tarihlerin (yoksa bugunun) otesinde
Private Function OzFut(ByVal c As Long) As Double
    Dim d As Long, ref As Double, has As Boolean, v As Variant, i As Long, n As Long, k As Long
    For d = 1 To mPN
        If d <> c And mPKind(d) = K_DATE And OzOk(d) Then
            If Not has Or oSt(d, 5) > ref Then ref = oSt(d, 5)
            has = True
        End If
    Next d
    If Not has Then ref = CDbl(Date)
    If Not OzOk(c) Then Exit Function
    v = oNV(c)
    For i = 1 To oRows
        If Not IsEmpty(v(i)) Then
            n = n + 1
            If v(i) > ref Then k = k + 1
        End If
    Next i
    If n > 0 Then OzFut = k / n
End Function


Private Sub OzNoteAdd(ByVal s As String)
    If Len(oNotes) > 0 Then oNotes = oNotes & " "
    oNotes = oNotes & s
End Sub


' Kapanmis isler (Bitti, Teslim edildi, Iptal) geciken ya da yaklasan sayilmaz (tarayicidaki OZ_CLOSED ile ayni)
Private Function OzIsClosed(ByVal v As Variant) As Boolean
    If VarType(v) <> vbString Then Exit Function
    If Len(CStr(v)) = 0 Then Exit Function
    OzIsClosed = InStr("|bitti|tamamlandi|tamam|kapandi|kapali|teslim edildi|iptal|iptal edildi|done|completed|complete|closed|cancelled|canceled|delivered|finished|", "|" & Fold(CStr(v)) & "|") > 0
End Function

Private Sub OzFindClosed()
    Dim c As Long, i As Long, v As Variant, opn As Boolean, k As String, lst As String
    oClosed = 0
    oClosedV = ""
    If oExp = 0 And oMove = 0 Then Exit Sub
    For c = 1 To mPN
        If oClosed = 0 And mPKind(c) = K_CAT And mPUniq(c) >= 2 And mPUniq(c) <= 12 Then
            v = OzCol(c)
            lst = ""
            opn = False
            For i = 1 To oRows
                k = OzKey(v(i))
                If OzIsClosed(k) Then
                    If InStr("|" & lst & "|", "|" & k & "|") = 0 Then lst = lst & IIf(Len(lst) > 0, "|", "") & k
                ElseIf Len(k) > 0 Then
                    opn = True
                End If
            Next i
            If Len(lst) > 0 And opn Then
                oClosed = c
                oClosedV = lst
            End If
        End If
    Next c
    If oClosed > 0 Then OzNoteAdd T2(mPNames(oClosed) & TX(" s\u00FCtununda ") & Replace(oClosedV, "|", ", ") & TX(" yazan sat\u0131rlar geciken ya da yakla\u015Fan say\u0131lmad\u0131."), "Rows with " & Replace(oClosedV, "|", ", ") & " in " & mPNames(oClosed) & " were not counted as late or upcoming.")
End Sub


' Tarih sutununun kapsamasi: farkli gun sayisi / ilk ile son gun arasi gun sayisi
Private Function OzCover(ByVal d As Long) As Double
    Dim v As Variant, i As Long, x As Double, a As Double, b As Double
    v = OzCol(d)
    a = 1E+300
    b = -1E+300
    For i = 1 To oRows
        If OzNum(v(i), x) Then
            If x < a Then a = x
            If x > b Then b = x
        End If
    Next i
    If b > a Then OzCover = mPUniq(d) / (Int(b) - Int(a) + 1)
End Function


'  c sutununun her degeri p sutununda tek bir degere mi denk geliyor (harf ve bosluk farki sayilmaz)?
Private Function OzDet(ByVal c As Long, ByVal p As Long) As Boolean
    Dim vc As Variant, vp As Variant, i As Long, a As String, b As String, m As Object, n As Long, ix As Long, vals() As String
    vc = OzCol(c)
    vp = OzCol(p)
    Set m = NewSet()
    ReDim vals(1 To oRows)
    For i = 1 To oRows
        a = Trim$(Fold(OzKey(vc(i))))
        b = Trim$(Fold(OzKey(vp(i))))
        If Len(a) > 0 And Len(b) > 0 Then
            ix = IndexGet(m, a)
            If ix = 0 Then
                n = n + 1
                vals(n) = b
                IndexPut m, a, n
            ElseIf vals(ix) <> b Then
                Exit Function
            End If
        End If
    Next i
    OzDet = (n > 0)
End Function


Private Sub OzRoles(ByVal keepProf As String)
    Dim c As Long, i As Long, j As Long, k As Long, d As Long, a As Long, b As Long, t As Long, q As Long, ser As Long, ent As Boolean, evLog As Boolean
    Dim x As Double, y As Double, z As Double, n As Long, ok As Long, best As Double, sc As Double, per As Double, r As Double, f As Double, mr As Double
    Dim past() As Long, nPast As Long, plan As Long, act As Long, prQ As Long, prP As Long, prV As Long, thT As Long, thQ As Long
    Dim meas() As Long, nM As Long, pm() As Long, nPm As Long, va As Variant, vb As Variant, vc As Variant, tc() As Long, nT As Long
    Dim cand As Long, bestC As Long, used As String, sel(1 To 4) As Long, sco() As Double
    Dim kid() As Boolean
    OzPrep
    oNotes = ""
    oTplName = ""
    oTplInfo = ""
    oMax = 0
    oLow = False
    oNR = 0
    oNX = 0
    oND = 0
    ' Ileri tarih
    oExp = 0
    best = 0
    For c = 1 To mPN
        If mPKind(c) = K_DATE And OzOk(c) Then
            sc = OzFut(c)
            If sc >= 0.25 And sc > best Then
                best = sc
                oExp = c
            End If
        End If
    Next c
    ' Gecmis tarihler: farkli degeri cok olan once
    ReDim past(1 To mPN)
    For c = 1 To mPN
        If mPKind(c) = K_DATE And c <> oExp And mPUniq(c) > 1 Then
            nPast = nPast + 1
            past(nPast) = c
        End If
    Next c
    For i = 1 To nPast - 1
        For j = i + 1 To nPast
            If mPUniq(past(j)) > mPUniq(past(i)) Then
                t = past(i)
                past(i) = past(j)
                past(j) = t
            End If
        Next j
    Next i
    ' Donemli anlik kayit: az tarih, her tarihte ayni kalemler
    oItem = 0
    ser = 0
    For k = 1 To nPast
        d = past(k)
        If mPUniq(d) >= 2 And mPUniq(d) <= 60 Then
            per = oRows / mPUniq(d)
            For c = 1 To mPN
                If ser = 0 And OzIsDim(c) Then
                    If mPUniq(c) >= 10 And mPUniq(c) >= per * 0.8 And mPUniq(c) <= per * 1.25 Then
                        ser = d
                        oItem = c
                    End If
                End If
            Next c
        End If
        If ser > 0 Then Exit For
    Next k
    If oItem = 0 And oRows >= 10 Then
        For c = 1 To mPN
            If OzIsDim(c) And mPUniq(c) >= oRows * 0.9 Then
                If oItem = 0 Then
                    oItem = c
                ElseIf mPUniq(c) > mPUniq(oItem) Then
                    oItem = c
                End If
            End If
        Next c
    End If
    If ser = 0 And oItem > 0 Then ent = (mPUniq(oItem) >= oRows * 0.9)
    ' Olculer (oran gibi duranlar haric)
    ReDim meas(1 To mPN)
    For c = 1 To mPN
        If mPKind(c) = K_NUM And mPUniq(c) > 1 And OzOk(c) Then
            If Not OzRate(c) Then
                nM = nM + 1
                meas(nM) = c
            End If
        End If
    Next c
    ' Plan cifti: cok guclu iliski, toplamlari yakin, biri belirgin daha yuvarlak
    For i = 1 To nM - 1
        For j = i + 1 To nM
            If plan = 0 Then
                a = meas(i)
                b = meas(j)
                If oSt(a, 2) <> 0 Then
                    f = oSt(b, 2) / oSt(a, 2)
                    If f >= 0.6 And f <= 1.6 Then
                        If OzCorr(a, b, r) Then
                            If r >= 0.9 Then
                                If oSt(b, 7) - oSt(a, 7) >= 0.3 Then
                                    plan = b
                                    act = a
                                ElseIf oSt(a, 7) - oSt(b, 7) >= 0.3 Then
                                    plan = a
                                    act = b
                                End If
                            End If
                        End If
                    End If
                End If
            End If
        Next j
    Next i
    ' Adi acikca plan/hedef olan sutun, duz (her ay ayni) bir plan olsa da toplami yakinsa plandir (tarayiciyla ayni)
    If plan = 0 Then
        For i = 1 To nM
            If plan = 0 And (InStr(DzWords(mPNames(meas(i))), " plan") > 0 Or InStr(DzWords(mPNames(meas(i))), " hedef") > 0 Or InStr(DzWords(mPNames(meas(i))), " butce") > 0 Or InStr(DzWords(mPNames(meas(i))), " target") > 0 Or InStr(DzWords(mPNames(meas(i))), " budget") > 0) Then
                act = 0
                For j = 1 To nM
                    If j <> i And oSt(meas(j), 2) > 0 Then
                        f = oSt(meas(i), 2) / oSt(meas(j), 2)
                        If f >= 0.6 And f <= 1.6 Then
                            If act = 0 Then
                                act = meas(j)
                            ElseIf Abs(oSt(meas(j), 2) - oSt(meas(i), 2)) < Abs(oSt(act, 2) - oSt(meas(i), 2)) Then
                                act = meas(j)
                            End If
                        End If
                    End If
                Next j
                If act > 0 Then plan = meas(i)
            End If
            If plan > 0 Then Exit For
        Next i
    End If
    ' Carpim: bir sutun diger ikisinin carpimi
    ReDim pm(1 To mPN)
    For i = 1 To nM
        If meas(i) <> plan And nPm < 8 Then
            nPm = nPm + 1
            pm(nPm) = meas(i)
        End If
    Next i
    For k = 1 To nPm
        If prV = 0 Then
            vc = oNV(pm(k))
            For i = 1 To nPm - 1
                For j = i + 1 To nPm
                    If prV = 0 And i <> k And j <> k Then
                        va = oNV(pm(i))
                        vb = oNV(pm(j))
                        n = 0
                        ok = 0
                        For q = 1 To oRows
                            If OzFull3(va(q), vb(q), vc(q)) Then
                                x = va(q)
                                y = vb(q)
                                z = vc(q)
                                n = n + 1
                                If Abs(z - x * y) <= Abs(z) * 0.01 + 0.011 Then ok = ok + 1
                            End If
                        Next q
                        If n >= 5 Then
                            If ok / n >= 0.9 Then
                                prV = pm(k)
                                If oSt(pm(i), 6) >= oSt(pm(j), 6) Then
                                    prQ = pm(i)
                                    prP = pm(j)
                                Else
                                    prQ = pm(j)
                                    prP = pm(i)
                                End If
                            End If
                        End If
                    End If
                Next j
            Next i
        End If
    Next k
    ' Esik: az farkli degerli bir sutun; bir olcu onun altinda kalabiliyor
    ReDim tc(1 To mPN)
    For c = 1 To mPN
        If mPKind(c) = K_NUM And mPUniq(c) > 1 And mPUniq(c) <= 12 And c <> plan And OzOk(c) Then
            ' Esik tam sayidir; kesirli az degerli sutun (birim fiyat gibi) esik sayilmaz
            If oSt(c, 4) >= 0 And oSt(c, 6) >= 0.95 Then
                nT = nT + 1
                tc(nT) = c
            End If
        End If
    Next c
    For c = 1 To mPN
        If mPKind(c) = K_CAT And mPUniq(c) > 1 And mPUniq(c) <= 12 And OzOk(c) Then
            If oSt(c, 4) >= 0 Then
                nT = nT + 1
                tc(nT) = c
            End If
        End If
    Next c
    For k = 1 To nT
        If thT = 0 Then
            t = tc(k)
            vb = oNV(t)
            For i = 1 To nM
                q = meas(i)
                If thT = 0 And q <> t And q <> plan And oSt(q, 6) >= 0.95 Then
                    va = oNV(q)
                    n = 0
                    ok = 0
                    For j = 1 To oRows
                        If OzFull2(va(j), vb(j)) Then
                            n = n + 1
                            If va(j) < vb(j) Then ok = ok + 1
                        End If
                    Next j
                    If oSt(t, 3) > 0.000000001 Then mr = oSt(q, 3) / oSt(t, 3) Else mr = oSt(q, 3) / 0.000000001
                    If n >= 10 Then
                        If ok / n >= 0.02 And ok / n <= 0.7 And mr >= 0.3 And mr <= 50 Then
                            thT = t
                            thQ = q
                        End If
                    End If
                End If
            Next i
        End If
    Next k
    oMin = thT
    ' Olay tarihi ya da kayit tarihi
    oDate = 0
    oMove = 0
    If ser > 0 Then
        oDate = ser
    ElseIf nPast > 0 Then
        d = past(1)
        ' Olay gunlugu: tarih araligindaki gunlerin cogunda kayit varsa (satis, islem, gonderi) olay tarihidir
        If ent And oExp = 0 Then evLog = (OzCover(d) >= 0.6)
        If ent And Not evLog And (mPUniq(d) / oRows > 0.8 Or oExp > 0 Or thT > 0 Or prV > 0 Or nPast >= 2) Then
            oMove = d
        Else
            oDate = d
        End If
    End If
    oSeries = (ser > 0)
    ' Veri turu
    If Len(keepProf) > 0 Then
        oProf = keepProf
    ElseIf ser > 0 Then
        oProf = "stok"
    ElseIf ent And Not evLog And (thT > 0 Or oExp > 0 Or prV > 0) Then
        oProf = "stok"
    ElseIf oDate > 0 Then
        oProf = "zaman"
    Else
        oProf = "liste"
    End If
    If oProf = "zaman" And oDate = 0 Then oProf = "liste"
    If oProf <> "stok" Then oSeries = False
    ' Ana olcu
    oMain = 0
    If prV > 0 Then
        oMain = prV
    ElseIf oProf = "stok" And thQ > 0 Then
        oMain = thQ
    Else
        For k = 1 To 2
            If oMain = 0 Then
                For i = 1 To nM
                    c = meas(i)
                    If c <> plan And c <> thT Then
                        If k = 2 Or oProf <> "stok" Or oSt(c, 6) >= 0.95 Then
                            If oMain = 0 Then
                                oMain = c
                            ElseIf OzLate(c) < OzLate(oMain) Or (OzLate(c) = OzLate(oMain) And Abs(oSt(c, 2)) > Abs(oSt(oMain, 2))) Then
                                oMain = c
                            End If
                        End If
                    End If
                Next i
            End If
        Next k
        If oMain = 0 Then
            For c = 1 To mPN
                If oMain = 0 And mPKind(c) = K_NUM And mPUniq(c) > 1 Then oMain = c
            Next c
        End If
    End If
    oQty = 0
    oVal = 0
    oPrice = 0
    If oProf = "stok" Then
        If prV > 0 Then
            oQty = prQ
            oVal = prV
            oPrice = prP
        ElseIf thQ > 0 Then
            oQty = thQ
        Else
            oQty = oMain
        End If
        ' Birim: miktar tam sayi, baska bir olcu kesirli ve pozitifse deger = miktar  birim
        If oVal = 0 And oQty > 0 Then
            If oSt(oQty, 6) >= 0.95 Then
                For i = 1 To nM
                    c = meas(i)
                    If oPrice = 0 And c <> oQty And c <> thT And c <> plan Then
                        If oSt(c, 4) > 0 And oSt(c, 6) < 0.5 Then oPrice = c
                    End If
                Next i
                If oPrice > 0 Then OzNoteAdd mPNames(oQty) & LX(TX(" tam say\u0131, ")) & mPNames(oPrice) & LX(" kesirli: ") & mPNames(oPrice) & LX(TX(" birim de\u011Fer say\u0131ld\u0131 (de\u011Fer = ")) & mPNames(oQty) & TX(" \u00D7 ") & mPNames(oPrice) & ")."
            End If
        End If
        If oVal > 0 Then oMain = oVal
    End If
    oTgt = 0
    If oMain > 0 And plan > 0 And act = oMain Then oTgt = plan
    If oMain = 0 Then
        oAgg = "count"
    Else
        oAgg = OzAggOf(oMain)
    End If
    ' Alt oran: kucuk bir sayim ana olcuyle birlikte artiyorsa
    If oMain > 0 And oAgg = "sum" Then
        If oSt(oMain, 6) >= 0.95 And oSt(oMain, 2) <> 0 Then
            For i = 1 To nM
                a = meas(i)
                If oNR = 0 And a <> oMain And a <> plan And a <> thT Then
                    If oSt(a, 6) >= 0.95 And Not OzNonAdd(a) Then
                        f = oSt(a, 2) / oSt(oMain, 2)
                        If oSt(a, 3) > 0.000000001 Then mr = oSt(oMain, 3) / oSt(a, 3) Else mr = oSt(oMain, 3) / 0.000000001
                        If f > 0 And f < 0.3 And mr <= 1000 Then
                            If OzCorr(a, oMain, r) Then
                                If r >= 0.3 Then
                                    oNR = 1
                                    oRLab(1) = mPNames(a) & " / " & mPNames(oMain)
                                    oRNum(1) = a
                                    oRDen(1) = oMain
                                    oRPct(1) = True
                                End If
                            End If
                        End If
                    End If
                End If
            Next i
        End If
    End If
    ' Kirilimlar: ana olcuyu en iyi aciklayanlar once
    ReDim sco(1 To mPN)
    For c = 1 To mPN
        sco(c) = -1E+300
        If OzIsDim(c) And c <> oItem And mPKind(c) <> K_ID And mPUniq(c) >= 2 And mPUniq(c) <= 200 And c <> thT Then
            If oMain > 0 Then
                sc = OzEta(c, oMain)
                If mPUniq(c) > 50 Then
                    sc = sc - 0.5
                ElseIf mPUniq(c) > 20 Then
                    sc = sc - 0.1
                End If
                If OzOk(c) Then sc = sc - 1
            Else
                sc = -mPUniq(c)
            End If
            sco(c) = sc
        End If
    Next c
    ' Alt kirilim sona: degeri baska bir kirilimi belirleyen (her urun kodu tek kategoride, her magaza tek bolgede)
    ' ve ondan cok degerli sutun, ust kirilimin arkasina gider. Yonetici once bolge ve kategoriyle dusunur (tarayicidaki gibi).
    ReDim kid(1 To mPN)
    For c = 1 To mPN
        If sco(c) > -1E+299 Then
            For k = 1 To mPN
                If k <> c And sco(k) > -1E+299 Then
                    If mPUniq(k) < mPUniq(c) Then
                        If OzDet(c, k) Then kid(c) = True
                    End If
                End If
            Next k
        End If
    Next c
    For c = 1 To mPN
        If kid(c) Then sco(c) = sco(c) - 1000
    Next c
    For k = 1 To 4
        bestC = 0
        For c = 1 To mPN
            If sco(c) > -1E+299 Then
                If bestC = 0 Then
                    bestC = c
                ElseIf sco(c) > sco(bestC) Then
                    bestC = c
                End If
            End If
        Next c
        If bestC = 0 Then Exit For
        oND = oND + 1
        oDims(oND) = bestC
        sco(bestC) = -1E+300
    Next k
    ' Ek olculer: kullanilmayanlar, oran gibi duranlar sonda, buyukten kucuge
    used = "," & oMain & "," & oTgt & "," & oQty & "," & oVal & "," & thT & "," & plan & ","
    If oNR > 0 Then used = used & oRNum(1) & ","
    For k = 1 To 2
        bestC = 0
        For c = 1 To mPN
            If mPKind(c) = K_NUM And mPUniq(c) > 1 And OzOk(c) And InStr(used, "," & c & ",") = 0 Then
                If bestC = 0 Then
                    bestC = c
                ElseIf ((OzRate(c) Or OzNonAdd(c)) And Not (OzRate(bestC) Or OzNonAdd(bestC))) Then
                ElseIf ((OzRate(bestC) Or OzNonAdd(bestC)) And Not (OzRate(c) Or OzNonAdd(c))) Or Abs(oSt(c, 2)) > Abs(oSt(bestC, 2)) Then
                    bestC = c
                End If
            End If
        Next c
        If bestC = 0 Then Exit For
        oNX = oNX + 1
        oExtra(oNX) = bestC
        oXAgg(oNX) = OzAggOf(bestC)
        ' Birim fiyat (deger = miktar  birim) toplanmaz, ortalamasi alinir
        If bestC = prP And prV > 0 Then oXAgg(oNX) = "mean"
        used = used & bestC & ","
    Next k
    ' Programin fark ettikleri
    OzFindClosed
    If oTgt > 0 Then OzNoteAdd T2(mPNames(oTgt) & ", " & mPNames(oMain) & LX(TX(" ile \u00E7ok yak\u0131n ilerliyor ve daha yuvarlak say\u0131lardan olu\u015Fuyor; plan ya da hedef olarak okundu.")), mPNames(oTgt) & " moves very closely with " & mPNames(oMain) & " and has rounder numbers; read as a plan or target.")
    If prV > 0 Then OzNoteAdd T2(mPNames(prV) & " = " & mPNames(prQ) & TX(" \u00D7 ") & mPNames(prP) & LX(TX(" ili\u015Fkisi bulundu.")), "Found the relationship " & mPNames(prV) & " = " & mPNames(prQ) & TX(" \u00D7 ") & mPNames(prP) & ".")
    If thT > 0 Then OzNoteAdd T2(mPNames(thQ) & ", " & mPNames(thT) & LX(TX(" ile kar\u015F\u0131la\u015Ft\u0131r\u0131ld\u0131 (e\u015Fik gibi duruyor).")), mPNames(thQ) & " was compared with " & mPNames(thT) & " (it looks like a threshold).")
    If oExp > 0 Then OzNoteAdd mPNames(oExp) & LX(TX(" ileriye uzanan bir tarih; yakla\u015Fan ve ge\u00E7en tarihler say\u0131ld\u0131."))
    If oNR > 0 Then OzNoteAdd T2(mPNames(oRNum(1)) & ", " & mPNames(oMain) & LX(TX(" ile birlikte art\u0131yor; oran\u0131 g\u00F6sterildi.")), mPNames(oRNum(1)) & " rises together with " & mPNames(oMain) & "; the ratio is shown.")
End Sub


Private Function OzProfName(ByVal p As String) As String
    Select Case p
        Case "stok": OzProfName = T2(LX("Kalem kalem durum listesi"), "Item-by-item status list")
        Case "zaman": OzProfName = T2(LX(TX("Zamana yay\u0131lan kay\u0131tlar")), "Records over time")
        Case Else: OzProfName = T2("Liste", "List")
    End Select
End Function


Private Function OzNm(ByVal c As Long) As String
    If c > 0 Then OzNm = mPNames(c)
End Function


Public Function OzRolesText() As String
    Dim s As String
    s = OzProfName(oProf)
    If oProf = "stok" Then
        If oQty > 0 Then s = s & LX(TX(" \u00B7 miktar: ")) & OzNm(oQty)
        If oVal > 0 Then
            s = s & LX(TX(" \u00B7 de\u011Fer: ")) & OzNm(oVal)
        ElseIf oPrice > 0 Then
            s = s & LX(TX(" \u00B7 birim: ")) & OzNm(oPrice)
        End If
        If oMin > 0 Then s = s & LX(TX(" \u00B7 e\u015Fik: ")) & OzNm(oMin)
        If oMove > 0 Then s = s & LX(TX(" \u00B7 kay\u0131t tarihi: ")) & OzNm(oMove)
        If oExp > 0 Then s = s & LX(TX(" \u00B7 ileri tarih: ")) & OzNm(oExp)
        If oSeries Then s = s & LX(TX(" \u00B7 rapor tarihi: ")) & OzNm(oDate)
    Else
        If oMain > 0 Then
            s = s & LX(TX(" \u00B7 \u00F6l\u00E7\u00FC: ")) & OzNm(oMain)
            If oAgg = "mean" Then s = s & LX(" (ortalama)")
        End If
        If oProf = "zaman" Then s = s & LX(TX(" \u00B7 tarih: ")) & OzNm(oDate)
        If oTgt > 0 Then s = s & TX(" \u00B7 plan: ") & OzNm(oTgt)
    End If
    If oND > 0 Then
        s = s & LX(TX(" \u00B7 k\u0131r\u0131l\u0131m: ")) & OzNm(oDims(1))
        If oND > 1 Then s = s & ", " & OzNm(oDims(2))
    End If
    OzRolesText = s
End Function


' Kullanici duzeltir: numarali listeden secer
Private Function OzPickCol(ByVal prompt As String, ByVal kind As Long, ByVal cur As Long, ByRef res As Long) As Boolean
    Dim s As String, c As Long, ans As String, n As Long, idx() As Long
    ReDim idx(0 To mPN)
    s = prompt & vbCrLf & LX("0 = (yok)") & vbCrLf
    For c = 1 To mPN
        If mPKind(c) = kind Or (kind = K_CAT And OzIsDim(c)) Then
            n = n + 1
            idx(n) = c
            s = s & n & " = " & mPNames(c) & IIf(c = cur, LX(TX("  (\u015Fimdiki)")), "") & vbCrLf
        End If
    Next c
    If Not AskTextUI(s, "", ans) Then Exit Function
    If Not IsDigitsOnly(ans) Then Exit Function
    If CLng(ans) > n Then Exit Function
    res = idx(CLng(ans))
    OzPickCol = True
End Function


Private Function OzFix() As Boolean
    Dim ans As String, c As Long, p As String
    If Not AskTextUI(T2(TX("Veri t\u00FCr\u00FC?"), "Data type?") & vbCrLf & "1 = " & OzProfName("zaman") & vbCrLf & "2 = " & OzProfName("stok") & vbCrLf & "3 = " & OzProfName("liste"), IIf(oProf = "zaman", "1", IIf(oProf = "stok", "2", "3")), ans) Then Exit Function
    Select Case Trim$(ans)
        Case "1": p = "zaman"
        Case "2": p = "stok"
        Case Else: p = "liste"
    End Select
    OzRoles p
    If oProf = "stok" Then
        If Not OzPickCol(LX(TX("Miktar hangi s\u00FCtunda?")), K_NUM, oQty, c) Then Exit Function
        oQty = c
        If Not OzPickCol(LX(TX("De\u011Fer s\u00FCtunu (yoksa 0, miktar \u00D7 birim hesaplan\u0131r)?")), K_NUM, oVal, c) Then Exit Function
        oVal = c
        If oVal = 0 Then
            If Not OzPickCol(LX(TX("Birim s\u00FCtunu (de\u011Fer = miktar \u00D7 birim)?")), K_NUM, oPrice, c) Then Exit Function
            oPrice = c
        End If
        If Not OzPickCol(LX(TX("E\u015Fik s\u00FCtunu (miktar bunun alt\u0131nda m\u0131)?")), K_NUM, oMin, c) Then Exit Function
        oMin = c
        If Not OzPickCol(LX(TX("Kay\u0131t tarihi (ya\u015F hesab\u0131)?")), K_DATE, oMove, c) Then Exit Function
        oMove = c
        If Not OzPickCol(LX(TX("\u0130leri tarih (yakla\u015Fan / ge\u00E7en)?")), K_DATE, oExp, c) Then Exit Function
        oExp = c
        If oVal > 0 Then oMain = oVal Else oMain = oQty
    Else
        If Not OzPickCol(LX(TX("Ana \u00F6l\u00E7\u00FC hangi s\u00FCtun?")), K_NUM, oMain, c) Then Exit Function
        oMain = c
        If oProf = "zaman" Then
            If Not OzPickCol(LX(TX("Tarih s\u00FCtunu?")), K_DATE, oDate, c) Then Exit Function
            oDate = c
            If oDate = 0 Then oProf = "liste"
        End If
        If Not OzPickCol(LX(TX("Plan / hedef s\u00FCtunu?")), K_NUM, oTgt, c) Then Exit Function
        oTgt = c
        If oMain = 0 Then
            oAgg = "count"
        Else
            oAgg = OzAggOf(oMain)
        End If
        If oNR > 0 Then
            If oRDen(1) <> oMain Then oNR = 0
        End If
    End If
    If Not OzPickCol(LX(TX("Ana k\u0131r\u0131l\u0131m?")), K_CAT, oDims(1), c) Then Exit Function
    If c > 0 Then
        oDims(1) = c
        If oND = 0 Then oND = 1
    End If
    OzFix = True
End Function


' ---------- Bicim yardimcilari (formul parcalari; yerel ayardan bagimsiz) ----------
Private Function OzFN(ByVal a As String) As String
    OzFN = "IF(ABS(" & a & ")>=1E6,FIXED(" & a & "/1E6,1)&""" & T2(LX(" Mn"), "M") & """,IF(ABS(" & a & ")>=1E4,FIXED(" & a & "/1E3,1)&""" & T2(" bin", "K") & """,FIXED(" & a & ",IF(ABS(" & a & ")<100,1,0))))"
End Function

Private Function OzFP(ByVal a As String, ByVal signed As Boolean) As String
    If OtoEN() Then
        If signed Then
            OzFP = "IF(" & a & TX(">=0,""+"",""\u2212"")&FIXED(ABS(") & a & ")*100,1)&""%"""
        Else
            OzFP = "FIXED(" & a & "*100,1)&""%"""
        End If
    ElseIf signed Then
        OzFP = "IF(" & a & TX(">=0,""+"",""\u2212"")&""%""&FIXED(ABS(") & a & ")*100,1)"
    Else
        OzFP = """%""&FIXED(" & a & "*100,1)"
    End If
End Function

Private Function OzFSN(ByVal a As String) As String
    OzFSN = "IF(" & a & ">0,""+"",IF(" & a & TX("<0,""\u2212"",""""))&") & OzFN("ABS(" & a & ")")
End Function

Private Function OzFD(ByVal a As String, ByVal g As String) As String
    Dim m As String
    If OtoEN() Then
        m = "CHOOSE(MONTH(" & a & "),""January"",""February"",""March"",""April"",""May"",""June"",""July"",""August"",""September"",""October"",""November"",""December"")"
    Else
        m = "CHOOSE(MONTH(" & a & TX("),""Ocak"",""\u015Eubat"",""Mart"",""Nisan"",""May\u0131s"",""Haziran"",""Temmuz"",""A\u011Fustos"",""Eyl\u00FCl"",""Ekim"",""Kas\u0131m"",""Aral\u0131k"")")
    End If
    If g = "month" Then
        OzFD = m & "&"" ""&YEAR(" & a & ")"
    ElseIf g = "year" Then
        OzFD = "YEAR(" & a & ")"
    ElseIf g = "quarter" Then
        OzFD = "YEAR(" & a & ")&"" " & T2(TX("\u00C7"), "Q") & """&INT((MONTH(" & a & ")+2)/3)"
    ElseIf g = "week" Then
        If OtoEN() Then
            OzFD = """week of ""&DAY(" & a & ")&"" ""&" & m & "&"" ""&YEAR(" & a & ")"
        Else
            OzFD = "DAY(" & a & ")&"" ""&" & m & "&"" ""&YEAR(" & a & TX(")&"" haftas\u0131""")
        End If
    Else
        OzFD = "DAY(" & a & ")&"" ""&" & m & "&"" ""&YEAR(" & a & ")"
    End If
End Function

Private Function OzVS(ByVal w As String) As String
    OzVS = T2(LCase$(w) & LX(TX(" g\u00F6re")), "vs " & w)
End Function

Private Function OzAll() As String
    OzAll = T2(LX(TX("(T\u00FCm\u00FC)")), "(All)")
End Function

Private Function OzDF() As String
    OzDF = T2("dd.mm.yyyy", "dd/mm/yyyy")
End Function

Private Function OzTxtPct(ByVal x As Double) As String
    If OtoEN() Then
        OzTxtPct = IIf(x >= 0, "+", TX("\u2212")) & Format$(Abs(x) * 100, "0.0") & "%"
    Else
        OzTxtPct = IIf(x >= 0, "+", TX("\u2212")) & "%" & Format$(Abs(x) * 100, "0.0")
    End If
End Function

Private Function OzTxtNum(ByVal x As Double) As String
    If Abs(x) >= 1000000# Then
        OzTxtNum = Format$(x / 1000000#, "0.0") & T2(LX(" Mn"), "M")
    ElseIf Abs(x) >= 10000# Then
        OzTxtNum = Format$(x / 1000#, "0.0") & T2(" bin", "K")
    Else
        OzTxtNum = Format$(x, "#,##0")
    End If
End Function


Private Function OA(ByVal r As Long, ByVal c As Long) As String
    OA = "$" & ColLetters(c) & "$" & r
End Function


Private Sub OzCard(ByVal i As Long, ByVal lbl As String, ByVal subF As String, ByVal f As String, ByVal fmt As String, ByVal dF As String)
    Dim c As Long
    c = 2 + (i - 1) * 3
    mOS.Cells(8, c).Value = "'" & lbl
    mOS.Cells(8, c).Font.Bold = True
    If Left$(subF, 1) = "=" Then
        mOS.Cells(9, c).Formula = subF
    Else
        mOS.Cells(9, c).Value = "'" & subF
    End If
    mOS.Cells(9, c).Font.Color = RGB(110, 108, 104)
    mOS.Cells(10, c).Formula = f
    mOS.Cells(10, c).NumberFormat = fmt
    mOS.Cells(10, c).Font.Size = 18
    mOS.Cells(10, c).Font.Bold = True
    mOS.Cells(10, c).HorizontalAlignment = -4131
    ' Buyuk sayi tek sutuna sigmaz (####): deger hucresi iki sutuna yayilir
    On Error Resume Next
    mOS.Range(mOS.Cells(10, c), mOS.Cells(10, c + 1)).Merge
    Err.Clear
    On Error GoTo 0
    If Len(dF) > 0 Then mOS.Cells(11, c).Formula = dF
    mOS.Cells(11, c).Font.Color = RGB(82, 81, 78)
    mOS.Range(mOS.Cells(8, c), mOS.Cells(12, c + 1)).Interior.Color = RGB(246, 246, 243)
    ' Uzun baslik ve aciklama yandaki karta tasmasin: iki sutuna yayilir, satir kaydirilir
    OzCardCell 8, c
    OzCardCell 9, c
    OzCardCell 11, c
    OzCardCell 12, c
End Sub


Private Sub OzCardCell(ByVal r As Long, ByVal c As Long)
    On Error Resume Next
    With mOS.Range(mOS.Cells(r, c), mOS.Cells(r, c + 1))
        .Merge
        .WrapText = True
        .VerticalAlignment = -4160
        .HorizontalAlignment = -4131
    End With
    Err.Clear
End Sub


' Kart ve tablo sayi bicimi: tam sayili toplam virgulsuz, otekiler iki ondalik ("64," gibi yarim bicim cikmasin)
Private Function OzNF(ByVal c As Long, ByVal agg As String) As String
    OzNF = "#,##0.00"
    If c < 1 Then
        OzNF = "#,##0"
    ElseIf agg <> "mean" And oSt(c, 6) >= 0.95 Then
        OzNF = "#,##0"
    End If
End Function


' Kaynak sutunun ozet sayfasindaki adi. Ad, ilk veri satirindan son dolu satira kadar uzanir
' (INDEX ile; gecici olmayan formul): veri altina yeni ay yapistirilinca ozet onu da hesaba katar.
' Ad tanimlanamazsa (eski surum, koruma) sabit araliga doner.
Private Function OzSrc(ByVal c As Long) As String
    Dim ws As String, cl As String, nm As String, f As String, k As Long, i As Long
    If mOzNoNm Then
        OzSrc = SrcRef(c)
        Exit Function
    End If
    On Error GoTo Fixed
    If mOzNmN = 0 Then
        ReDim mOzNames(1 To mPN)
        mOzNmN = mPN
    End If
    If Len(mOzNames(c)) > 0 Then
        OzSrc = mOzNames(c)
        Exit Function
    End If
    ws = "'" & Replace(mPWs.Name, "'", "''") & "'!"
    If Len(mOzLastNm) = 0 Then
        f = ""
        For i = 1 To mPN
            cl = ColLetters(mPCol1 + i - 1)
            f = f & IIf(Len(f) > 0, ",", "") & "COUNTA(" & ws & "$" & cl & "$" & mPFirst & ":$" & cl & "$1048576)"
        Next i
        mOzLastNm = T2("Son_satir", "Last_row")
        mOS.Names.Add Name:=mOzLastNm, RefersTo:="=" & (mPFirst - 1) & "+MAX(" & f & ")"
    End If
    cl = ColLetters(mPCol1 + c - 1)
    nm = OzNameSafe(mPNames(c))
    k = 1
    Do While OzNameUsed(nm & IIf(k > 1, "_" & k, ""))
        k = k + 1
    Loop
    If k > 1 Then nm = nm & "_" & k
    mOS.Names.Add Name:=nm, RefersTo:="=" & ws & "$" & cl & "$" & mPFirst & ":INDEX(" & ws & "$" & cl & ":$" & cl & "," & mOzLastNm & ")"
    mOzNames(c) = nm
    ' Ilk adda saglama: ad bu veride dogru satir sayisini vermiyorsa (or. ayraclari farkli okuyan uygulama) adsiz devam
    If Not OzNameOk(nm) Then GoTo Fixed
    OzSrc = nm
    Exit Function
Fixed:
    Err.Clear
    mOzNoNm = True
    OzSrc = SrcRef(c)
End Function


Private Function OzNameOk(ByVal nm As String) As Boolean
    Dim t As Object, v As Variant
    On Error GoTo No
    Set t = mOS.Range("AQ8")
    t.Formula = "=ROWS(" & nm & ")"
    t.Calculate
    v = t.Value
    t.ClearContents
    If Not IsError(v) Then
        If IsNumeric(v) Then OzNameOk = (CLng(v) >= mPLast - mPFirst + 1)
    End If
    If Not OzNameOk Then OzDropNames
    Exit Function
No:
    Err.Clear
    OzDropNames
End Function


Private Sub OzDropNames()
    Dim n As Object
    On Error Resume Next
    For Each n In mOS.Names
        If InStr(1, n.Name, "!v_", vbTextCompare) > 0 Or Left$(LCase$(n.Name), 2) = "v_" Or InStr(1, n.Name, mOzLastNm, vbTextCompare) > 0 Then n.Delete
    Next n
    Err.Clear
End Sub


Private Function OzNameUsed(ByVal nm As String) As Boolean
    Dim i As Long
    If LCase$(nm) = LCase$(mOzLastNm) Then
        OzNameUsed = True
        Exit Function
    End If
    For i = 1 To mOzNmN
        If LCase$(mOzNames(i)) = LCase$(nm) Then
            OzNameUsed = True
            Exit Function
        End If
    Next i
End Function


' Sutun basligindan Excel adi: Turkce harfler sadelesir, harf/rakam disi _ olur, basa v_ (hucre adresine benzemesin)
Private Function OzNameSafe(ByVal s As String) As String
    Dim i As Long, ch As String, o As String, a As String, b As String
    a = TX("\u00E7\u011F\u0131\u00F6\u015F\u00FC\u00C7\u011E\u0130\u00D6\u015E\u00DC")
    b = "cgiosuCGIOSU"
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr(1, a, ch, vbBinaryCompare) > 0 Then ch = Mid$(b, InStr(1, a, ch, vbBinaryCompare), 1)
        If ch Like "[A-Za-z0-9]" Then o = o & ch Else o = o & "_"
    Next i
    Do While InStr(o, "__") > 0
        o = Replace(o, "__", "_")
    Loop
    If Right$(o, 1) = "_" Then o = Left$(o, Len(o) - 1)
    If Left$(o, 1) = "_" Then o = Mid$(o, 2)
    If Len(o) = 0 Then o = "sutun"
    OzNameSafe = Left$("v_" & o, 40)
End Function


' Grafik olcegi (tarayici ciktisindaki ozxl.js ile ayni): degerler 60 sutun sagdaki yardimci sutunda canli formulle
' bine ya da milyona bolunur, baslik birimi hucreden alir. Etiket ve eksen yerlesik General biciminde: ozel bicim
' Turkce Windows'ta grafige baglaninca ayraclariyla saklanip yanlis okunuyor ("#.##0" -> 40,0).
' Satirlar: r1-1 baslik kopyasi, r1-2 en buyuk mutlak deger, r1-3 olcek (10 bin ve ustu bin, 1 milyon ve ustu milyon), r1-4 grafik basligi.
Private Sub OzScaleSetup(ByRef yr As Object, ByRef y2 As Object, ByVal title As String, ByRef tCell As Object)
    Dim r1 As Long, r2 As Long, h As Long, mx As String, m As String, sc As String, r As Long, c2 As Long
    r1 = yr.Row
    r2 = r1 + yr.Rows.Count - 1
    h = yr.Column + 60
    mx = "MAX(" & yr.Address & "),-MIN(" & yr.Address & ")"
    If Not y2 Is Nothing Then mx = mx & ",MAX(" & y2.Address & "),-MIN(" & y2.Address & ")"
    OzHelp r1 - 1, h, "=" & mOS.Cells(r1 - 1, yr.Column).Address
    OzHelp r1 - 2, h, "=MAX(" & mx & ")"
    m = mOS.Cells(r1 - 2, h).Address
    sc = mOS.Cells(r1 - 3, h).Address
    OzHelp r1 - 3, h, "=IF(" & m & ">=1000000,1000000,IF(" & m & ">=10000,1000,1))"
    OzHelp r1 - 4, h, "=""" & OzQ(title) & """&IF(" & sc & "=1000,""" & T2(" (bin)", " (thousands)") & """,IF(" & sc & "=1000000,""" & T2(" (milyon)", " (millions)") & """,""""))"
    Set tCell = mOS.Cells(r1 - 4, h)
    For r = r1 To r2
        OzHelp r, h, OzScaleF(mOS.Cells(r, yr.Column).Address, m, sc)
    Next r
    Set yr = mOS.Range(mOS.Cells(r1, h), mOS.Cells(r2, h))
    If Not y2 Is Nothing Then
        c2 = y2.Column
        If c2 + 60 <> h Then OzHelp r1 - 1, c2 + 60, "=" & mOS.Cells(r1 - 1, c2).Address
        For r = r1 To r2
            OzHelp r, c2 + 60, OzScaleF(mOS.Cells(r, c2).Address, m, sc)
        Next r
        Set y2 = mOS.Range(mOS.Cells(r1, c2 + 60), mOS.Cells(r2, c2 + 60))
    End If
End Sub


Private Function OzScaleF(ByVal x As String, ByVal m As String, ByVal sc As String) As String
    OzScaleF = "=IF(ISNUMBER(" & x & "),ROUND(" & x & "/" & sc & ",IF(" & m & "/" & sc & "<10,2,IF(" & m & "/" & sc & "<100,1,0))),"""")"
End Function


Private Sub OzHelp(ByVal r As Long, ByVal c As Long, ByVal f As String)
    mOS.Cells(r, c).Formula = f
    mOS.Cells(r, c).Font.Color = RGB(150, 150, 150)
End Sub


' Kartin altindaki Hesap satiri: sayinin nasil bulundugu
Private Sub OzCalc(ByVal i As Long, ByVal f As String)
    Dim c As Long
    c = 2 + (i - 1) * 3
    If Left$(f, 1) = "=" Then
        mOS.Cells(12, c).Formula = f
    Else
        mOS.Cells(12, c).Value = "'" & f
    End If
    mOS.Cells(12, c).Font.Size = 9
    mOS.Cells(12, c).Font.Color = RGB(110, 108, 104)
End Sub


Private Function OzQ(ByVal s As String) As String
    OzQ = Replace(s, """", "")
End Function


Private Function OzDelta(ByVal a As String, ByVal b As String, ByVal word As String) As String
    OzDelta = "=IF(N(" & b & ")=0,"""",IF(" & a & ">=" & b & TX(",""\u25B2 "",""\u25BC "")&") & OzFP(a & "/" & b & "-1", True) & "&"" " & word & """)"
End Function


Private Sub OzAlert(ByVal txt As String, ByVal sev As String)
    If mOzAlertRow > 18 Then Exit Sub
    mOS.Cells(mOzAlertRow, 2).Value = "'" & ChrW$(9679)
    Select Case sev
        Case "kotu": mOS.Cells(mOzAlertRow, 2).Font.Color = RGB(198, 47, 47)
        Case "iyi": mOS.Cells(mOzAlertRow, 2).Font.Color = RGB(27, 127, 75)
        Case Else: mOS.Cells(mOzAlertRow, 2).Font.Color = RGB(183, 119, 0)
    End Select
    mOS.Cells(mOzAlertRow, 3).Value = "'" & txt
    mOzAlertRow = mOzAlertRow + 1
End Sub


Private Function OzChart(ByVal kind As Long, ByVal r1 As Long, ByVal c1 As Long, ByVal r2 As Long, ByVal c2 As Long, ByVal title As String, ByVal xr As Object, ByVal yr As Object, ByVal y2 As Object, ByVal n2 As String) As Object
    Dim co As Object, ch As Object, s As Object, x As Double, y As Double, w As Double, h As Double, tCell As Object
    OzScaleSetup yr, y2, title, tCell
    ' Grafik cizilemezse ozet yine kurulur
    On Error GoTo Fail
    x = mOS.Cells(r1, c1).Left
    y = mOS.Cells(r1, c1).Top
    w = mOS.Cells(r2, c2).Left - x
    h = mOS.Cells(r2, c2).Top - y
    Set co = mOS.ChartObjects.Add(x, y, w, h)
    Set ch = co.Chart
    ch.ChartType = kind
    Do While ch.SeriesCollection.Count > 0
        ch.SeriesCollection(1).Delete
    Loop
    Set s = ch.SeriesCollection.NewSeries
    s.XValues = xr
    s.Values = yr
    On Error Resume Next
    ' Seri adi tablo basligindan (tarayici ciktisinda da oyle): lejantta olcunun adi gorunur
    s.Name = "='" & mOS.Name & "'!" & mOS.Cells(yr.Row - 1, yr.Column).Address
    ch.HasTitle = True
    ch.ChartTitle.Text = title
    ' Baslik hucreden: olcek birimi (bin/milyon) donem degisince de dogru kalir
    ch.ChartTitle.Formula = "='" & mOS.Name & "'!" & tCell.Address
    ch.ChartTitle.Font.Size = 12
    ch.ChartTitle.Font.Bold = True
    ch.HasLegend = Not (y2 Is Nothing)
    ' Yardimci sutunlar gizli: grafik gizli hucreleri de cizsin
    ch.PlotVisibleOnly = False
    If kind = 57 Then
        ch.Axes(1).ReversePlotOrder = True
        ' Kategori adlari eksi cubuklarin ustune binmesin: eksenin disinda
        ch.Axes(1).TickLabelPosition = -4134
        s.Format.Fill.ForeColor.RGB = RGB(42, 120, 214)
    End If
    ' Veri etiketleri: cubukta hepsi, cizgide 13 noktaya kadar hepsi, fazlasinda son nokta
    ' Bicim kaynak hucrelere yazilir (hucre bicimi Windows dilinden bagimsizdir); etiket ve eksen ona baglanir
    yr.NumberFormat = "General"
    If Not y2 Is Nothing Then y2.NumberFormat = "General"
    ch.Axes(2).TickLabels.NumberFormatLinked = True
    ch.Axes(2).TickLabels.Font.Size = 9
    ch.Axes(1).TickLabels.Font.Size = 9
    If kind = 57 Or kind = 51 Then
        s.HasDataLabels = True
        s.DataLabels.NumberFormatLinked = True
        s.DataLabels.Font.Size = 9
    Else
        s.Format.Line.ForeColor.RGB = RGB(42, 120, 214)
        If yr.Cells.Count <= 13 Then
            s.HasDataLabels = True
            s.DataLabels.NumberFormatLinked = True
            s.DataLabels.Font.Size = 9
            s.DataLabels.Position = 0
        Else
            s.Points(yr.Cells.Count).HasDataLabel = True
            s.Points(yr.Cells.Count).DataLabel.NumberFormatLinked = True
            s.Points(yr.Cells.Count).DataLabel.Position = 0
        End If
    End If
    If Not y2 Is Nothing Then
        Set s = ch.SeriesCollection.NewSeries
        s.XValues = xr
        s.Values = y2
        s.Name = n2
        s.Format.Line.DashStyle = 4
        s.Format.Line.ForeColor.RGB = RGB(137, 135, 129)
        ch.Legend.Position = -4107
    End If
    Err.Clear
    On Error GoTo 0
    Set OzChart = ch
    Exit Function
Fail:
    Err.Clear
    Set OzChart = Nothing
End Function


Private Sub OzDivergeColors(ByVal ch As Object, ByVal low As Boolean)
    Dim s As Object
    If ch Is Nothing Then Exit Sub
    On Error Resume Next
    Set s = ch.SeriesCollection(1)
    s.Format.Fill.ForeColor.RGB = RGB(42, 120, 214)
    s.InvertIfNegative = True
    s.InvertColor = RGB(137, 135, 129)
    Err.Clear
End Sub


Private Function OzPStart(ByVal x As Double, ByVal g As String) As Double
    Dim d As Date
    d = CDate(Int(x))
    If g = "month" Then
        OzPStart = CDbl(DateSerial(Year(d), Month(d), 1))
    ElseIf g = "quarter" Then
        OzPStart = CDbl(DateSerial(Year(d), ((Month(d) - 1) \ 3) * 3 + 1, 1))
    ElseIf g = "year" Then
        OzPStart = CDbl(DateSerial(Year(d), 1, 1))
    ElseIf g = "week" Then
        OzPStart = Int(x) - (Weekday(d, vbMonday) - 1)
    Else
        OzPStart = Int(x)
    End If
End Function

Private Function OzPNext(ByVal x As Double, ByVal g As String) As Double
    Dim d As Date
    d = CDate(x)
    If g = "month" Then
        OzPNext = CDbl(DateSerial(Year(d), Month(d) + 1, 1))
    ElseIf g = "quarter" Then
        OzPNext = CDbl(DateSerial(Year(d), Month(d) + 3, 1))
    ElseIf g = "year" Then
        OzPNext = CDbl(DateSerial(Year(d) + 1, 1, 1))
    ElseIf g = "week" Then
        OzPNext = x + 7
    Else
        OzPNext = x + 1
    End If
End Function

Private Function OzNextF(ByVal a As String, ByVal g As String) As String
    If g = "month" Then
        OzNextF = "=EDATE(" & a & ",1)"
    ElseIf g = "quarter" Then
        OzNextF = "=EDATE(" & a & ",3)"
    ElseIf g = "year" Then
        OzNextF = "=EDATE(" & a & ",12)"
    ElseIf g = "week" Then
        OzNextF = "=" & a & "+7"
    Else
        OzNextF = "=" & a & "+1"
    End If
End Function


' ---------- Ara toplam satirlari ----------
Private Function OzIsTotal(ByVal v As Variant) As Boolean
    Dim f As String
    If VarType(v) <> vbString Then Exit Function
    f = Fold(CStr(v))
    OzIsTotal = (f = "toplam" Or f = "genel toplam" Or f = "ara toplam" Or f = "total" Or f = "grand total" Or f = "subtotal" Or f = "sub total" Or f = "sum")
End Function


Private Sub OzFindTotals()
    Dim c As Long, v As Variant, i As Long
    oTotCol = 0
    oNSkip = 0
    ReDim oSkip(1 To oRows)
    For c = 1 To mPN
        If mPKind(c) = K_CAT Or mPKind(c) = K_TEXT Then
            v = OzCol(c)
            For i = 1 To oRows
                If OzIsTotal(v(i)) Then
                    If Not oSkip(i) Then
                        oSkip(i) = True
                        oNSkip = oNSkip + 1
                    End If
                    If oTotCol = 0 Then oTotCol = c
                End If
            Next i
        End If
    Next c
    OzFindOutliers
End Sub


' Aykiri satir: sayi sutununda ceyrekler acikliginin 10 kati disinda, sutunun %1'inden az, geri kalan en buyuk degerin
' en az 10 kati (basamak kaymasi), toplam en cok 5 satir
' (tarayicidaki data.js ile ayni). Bu satirlar hesaba katilmaz; $B$4 "Dahil" yapilinca formuller onlari da sayar.
Private Sub OzFindOutliers()
    Dim c As Long, v As Variant, i As Long, x As Double, xs() As Double, n As Long, q1 As Double, q3 As Double, iqr As Double
    Dim hi As Double, lo As Double, cnt As Long, mark() As Boolean, nRow As Long, k As Long, j As Long, dup As Boolean
    Dim tc() As Long, tv() As Double, nT As Long, maxN As Double, minN As Double
    oNOut = 0
    ReDim mark(1 To oRows)
    ReDim tc(1 To 6)
    ReDim tv(1 To 6)
    For c = 1 To mPN
        If mPKind(c) = K_NUM Then
            v = OzCol(c)
            n = 0
            ReDim xs(1 To oRows)
            For i = 1 To oRows
                If Not oSkip(i) Then
                    If OzNum(v(i), x) Then
                        n = n + 1
                        xs(n) = x
                    End If
                End If
            Next i
            If n >= 20 Then
                QuickSortD xs, 1, n
                q1 = xs(Int((n - 1) * 0.25) + 1)
                q3 = xs(Int((n - 1) * 0.75) + 1)
                iqr = q3 - q1
                If iqr > 0 Then
                    hi = q3 + 10 * iqr
                    lo = q1 - 10 * iqr
                    cnt = 0
                    maxN = -1E+300
                    minN = 1E+300
                    For i = 1 To oRows
                        If Not oSkip(i) Then
                            If OzNum(v(i), x) Then
                                If x > hi Or x < lo Then cnt = cnt + 1
                                If x <= hi And x > maxN Then maxN = x
                                If x >= lo And x < minN Then minN = x
                            End If
                        End If
                    Next i
                    ' Yalniz basamak kaymasi gibi duranlar: geri kalan en buyuk degerin en az 10 kati (tarayicidaki gibi)
                    If cnt > 0 And cnt < n * 0.01 Then
                        For i = 1 To oRows
                            If Not oSkip(i) Then
                                If OzNum(v(i), x) Then
                                    If (x > hi And maxN > 0 And x >= 10 * maxN) Or (x < lo And minN < 0 And x <= 10 * minN) Then
                                        If Not mark(i) Then
                                            mark(i) = True
                                            nRow = nRow + 1
                                        End If
                                        dup = False
                                        For j = 1 To nT
                                            If tc(j) = c And tv(j) = x Then dup = True
                                        Next j
                                        If Not dup And nT < 6 Then
                                            nT = nT + 1
                                            tc(nT) = c
                                            tv(nT) = x
                                        End If
                                    End If
                                End If
                            End If
                        Next i
                    End If
                End If
            End If
        End If
    Next c
    If nRow = 0 Or nRow > 5 Then Exit Sub
    oNOut = nRow
    ReDim oOutC(1 To nT)
    ReDim oOutV(1 To nT)
    For k = 1 To nT
        oOutC(k) = tc(k)
        oOutV(k) = tv(k)
    Next k
    For i = 1 To oRows
        If mark(i) Then oSkip(i) = True
    Next i
End Sub


Private Function OzOutIn() As String
    OzOutIn = T2("Dahil", "Included")
End Function


' Aykiri satir notu: hangi deger hesaba katilmadi (tarayicidaki ozOutNote ile ayni)
Private Function OzOutNote() As String
    Dim k As Long, ex As String
    For k = 1 To UBound(oOutC)
        If k <= 2 Then
            If Len(ex) > 0 Then ex = ex & ", "
            ex = ex & mPNames(oOutC(k)) & " " & Format$(oOutV(k), "#,##0")
        End If
    Next k
    OzOutNote = oNOut & T2(TX(" ayk\u0131r\u0131 sat\u0131r hesaba kat\u0131lmad\u0131 ("), " outlier rows were left out (") & ex & ")."
End Function


' Sayi, formulde yerel ayardan bagimsiz yazilir (olcut metni Excel'de birlestirilirken yerel ayara cevrilir)
Private Function OzNumLit(ByVal x As Double) As String
    OzNumLit = Trim$(Str$(x))
End Function


' ---------- Suzgecler: acilir listeler, butun formullere bagli ----------
Private Sub OzFilters()
    Dim k As Long, c As Long, v As Variant, keys As Object, i As Long, n As Long, key As String, col As Long, lc As Long
    oNF = 0
    For k = 1 To oND
        If oNF < 3 Then
            c = oDims(k)
            oNF = oNF + 1
            oFDim(oNF) = c
            col = 11 + (oNF - 1) * 3
            lc = 29 + oNF
            mOS.Cells(5, col).Value = "'" & mPNames(c)
            mOS.Cells(5, col).Font.Bold = True
            oFCell(oNF) = OA(5, col + 1)
            mOS.Cells(5, col + 1).Value = OzAll()
            mOS.Cells(5, col + 1).Interior.Color = RGB(255, 247, 214)
            mOS.Cells(4, lc).Value = "'" & mPNames(c)
            mOS.Cells(5, lc).Value = OzAll()
            v = OzCol(c)
            Set keys = NewSet()
            n = 0
            For i = 1 To oRows
                If Not oSkip(i) Then
                    key = OzKey(v(i))
                    If Len(key) > 0 And n < 300 Then
                        If IndexGet(keys, key) = 0 Then
                            n = n + 1
                            IndexPut keys, key, n
                            If VarType(v(i)) = vbString Then
                                mOS.Cells(5 + n, lc).Value = "'" & key
                            Else
                                mOS.Cells(5 + n, lc).Value = v(i)
                            End If
                        End If
                    End If
                End If
            Next i
            On Error Resume Next
            mOS.Cells(5, col + 1).Validation.Delete
            mOS.Cells(5, col + 1).Validation.Add Type:=3, AlertStyle:=1, Formula1:="=" & OA(5, lc) & ":" & OA(5 + n, lc)
            Err.Clear
            On Error GoTo 0
        End If
    Next k
    If oNF > 0 Then
        mOS.Range("K4").Value = LX(TX("'S\u00FCzge\u00E7ler: sar\u0131 listeden se\u00E7ince kartlar, c\u00FCmle, grafikler ve tablolar o se\u00E7ime g\u00F6re hesaplan\u0131r."))
        mOS.Range("K4").Font.Color = RGB(110, 108, 104)
    End If
End Sub


' SUMIFS/COUNTIFS icin ek olcut ciftleri (basinda virgul); exceptCol suzgeci disarida birakilir
Private Function OzFS(ByVal exceptCol As Long) As String
    Dim k As Long, s As String, r As String
    For k = 1 To oNF
        If oFDim(k) <> exceptCol Then
            s = s & "," & OzSrc(oFDim(k)) & ",IF(" & oFCell(k) & "=""" & OzAll() & """,""<>""&CHAR(1)," & oFCell(k) & ")"
        End If
    Next k
    If oTotCol > 0 Then
        r = OzSrc(oTotCol)
        s = s & "," & r & ",""<>*toplam""," & r & ",""<>*total"""
    End If
    For k = 1 To oNOut
        If k > UBound(oOutC) Then Exit For
        s = s & "," & OzSrc(oOutC(k)) & ",IF($B$4=""" & OzOutIn() & """,""<>""&CHAR(1),""<>""&" & OzNumLit(oOutV(k)) & ")"
    Next k
    OzFS = s
End Function


' SUMPRODUCT icin carpan (basinda *)
Private Function OzFM(ByVal exceptCol As Long) As String
    Dim k As Long, s As String, r As String
    For k = 1 To oNF
        If oFDim(k) <> exceptCol Then
            s = s & "*((" & oFCell(k) & "=""" & OzAll() & """)+(" & OzSrc(oFDim(k)) & "=" & oFCell(k) & ")>0)"
        End If
    Next k
    If oTotCol > 0 Then
        r = OzSrc(oTotCol)
        s = s & "*(RIGHT(LOWER(" & r & "),6)<>""toplam"")*(RIGHT(LOWER(" & r & "),5)<>""total"")"
    End If
    For k = 1 To oNOut
        If k > UBound(oOutC) Then Exit For
        s = s & "*(($B$4=""" & OzOutIn() & """)+(" & OzSrc(oOutC(k)) & "<>" & OzNumLit(oOutV(k)) & ")>0)"
    Next k
    OzFM = s
End Function


' Bozuk kodlanmis Turkce ( - I) veri araliginda: sayar, fixIt ise hucreye onarilmis degeri yazar.
' Formullu hucreye dokunmaz. Tarayicidaki gibi yalniz iki baytlik kaliplar (FixMojibakePairs).
Private Function OzMojScan(ByVal fixIt As Boolean, ByRef ex As String) As Long
    Dim rng As Object, v As Variant, fm As Variant, r As Long, c As Long, t As String, f As String, n As Long
    Set rng = mPWs.Range(mPWs.Cells(mPFirst, mPCol1), mPWs.Cells(mPLast, mPCol1 + mPN - 1))
    If rng.Cells.Count = 1 Then Exit Function
    v = rng.Value
    fm = rng.Formula
    ex = ""
    For r = 1 To UBound(v, 1)
        For c = 1 To UBound(v, 2)
            If VarType(v(r, c)) = vbString Then
                If Left$(CStr(fm(r, c)), 1) <> "=" Then
                    t = CStr(v(r, c))
                    f = FixMojibakePairs(t)
                    If f <> t Then
                        n = n + 1
                        If Len(ex) = 0 Then ex = t & TX(" \u2192 ") & f
                        If fixIt Then rng.Cells(r, c).Value = f
                    End If
                End If
            End If
        Next c
    Next r
    OzMojScan = n
End Function


' Farkli yazimlar (tarayicidaki "Farkli yazimlari birlestir" ile ayni kural): harf buyuklugu, Turkce karakter,
' bastaki/sondaki bosluk ve noktalama farki ayni deger sayilir. Dogru yazim: once duzgun buyuk/kucuk harf, sonra Turkce
' karakterli olan, sonra en sik gecen. Sayi ve tarih sutunlarina, formullu hucrelere dokunulmaz.
' fixIt ise farkli yazilmis hucrelere dogru yazim yazilir. ex: ilk ornek, notes: sutun basina not (vbLf ile).
Private Function OzVarScan(ByVal fixIt As Boolean, ByRef ex As String, ByRef notes As String) As Long
    Dim rng As Object, v As Variant, fm As Variant, r As Long, c As Long, t As String, n As Long, k As String
    Dim m As Object, ix As Long, nG As Long, gN() As Long, gTo() As String, j As Long, best As Long, vv() As String, vc() As Long
    Dim i As Long, nMul As Long, colEx As String, shown As Long
    Set rng = mPWs.Range(mPWs.Cells(mPFirst, mPCol1), mPWs.Cells(mPLast, mPCol1 + mPN - 1))
    If rng.Cells.Count = 1 Then Exit Function
    v = rng.Value
    fm = rng.Formula
    ex = ""
    notes = ""
    For c = 1 To mPN
        If mPKind(c) <> K_NUM And mPKind(c) <> K_DATE Then
            Set m = NewSet()
            nG = 0
            ' Her grup icin en cok 16 farkli yazim tutulur
            ReDim gN(1 To 1)
            ReDim vv(1 To 16, 1 To 1)
            ReDim vc(1 To 16, 1 To 1)
            For r = 1 To UBound(v, 1)
                If VarType(v(r, c)) = vbString Then
                    If Left$(CStr(fm(r, c)), 1) <> "=" Then
                        t = OzVarClean(CStr(v(r, c)))
                        k = OzVarKey(t)
                        If Len(k) > 0 Then
                            ix = IndexGet(m, k)
                            If ix = 0 Then
                                nG = nG + 1
                                ReDim Preserve gN(1 To nG)
                                ReDim Preserve vv(1 To 16, 1 To nG)
                                ReDim Preserve vc(1 To 16, 1 To nG)
                                IndexPut m, k, nG
                                ix = nG
                            End If
                            For j = 1 To gN(ix)
                                If vv(j, ix) = t Then Exit For
                            Next j
                            If j > gN(ix) And j <= 16 Then
                                gN(ix) = j
                                vv(j, ix) = t
                            End If
                            If j <= 16 Then vc(j, ix) = vc(j, ix) + 1
                        End If
                    End If
                End If
            Next r
            If nG > 0 Then
                ReDim gTo(1 To nG)
                nMul = 0
                colEx = ""
                For i = 1 To nG
                    best = 1
                    For j = 2 To gN(i)
                        If OzVarBetter(vv(j, i), vc(j, i), vv(best, i), vc(best, i)) Then best = j
                    Next j
                    gTo(i) = vv(best, i)
                    If gN(i) > 1 Then
                        nMul = nMul + 1
                        If Len(colEx) = 0 Then
                            shown = 0
                            For j = 1 To gN(i)
                                If j <> best And shown < 3 Then
                                    colEx = colEx & IIf(shown > 0, ", ", "") & vv(j, i)
                                    shown = shown + 1
                                End If
                            Next j
                            colEx = colEx & TX(" \u2192 ") & gTo(i)
                        End If
                    End If
                Next i
                For r = 1 To UBound(v, 1)
                    If VarType(v(r, c)) = vbString Then
                        If Left$(CStr(fm(r, c)), 1) <> "=" Then
                            k = OzVarKey(OzVarClean(CStr(v(r, c))))
                            If Len(k) > 0 Then
                                ix = IndexGet(m, k)
                                If CStr(v(r, c)) <> gTo(ix) Then
                                    n = n + 1
                                    If fixIt Then rng.Cells(r, c).Value = gTo(ix)
                                End If
                            End If
                        End If
                    End If
                Next r
                If nMul > 0 Then
                    notes = notes & mPNames(c) & ": " & nMul & T2(TX(" de\u011Ferin farkl\u0131 yaz\u0131mlar\u0131 birle\u015Fti. \u00D6rnek: "), " values had spelling variants merged. Example: ") & colEx & vbLf
                    If Len(ex) = 0 Then ex = mPNames(c) & ": " & colEx
                End If
            End If
        End If
    Next c
    OzVarScan = n
End Function


' Bosluklari tek bosluga indirip bastan/sondan kirpar (tarayici okurken aynisini yapar)
Private Function OzVarClean(ByVal s As String) As String
    s = Replace(s, vbTab, " ")
    s = Replace(s, ChrW$(160), " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    Do While InStr(s, "  ") > 0
        s = Replace(s, "  ", " ")
    Loop
    OzVarClean = Trim$(s)
End Function


' Birlestirme anahtari: sadelestirilmis harf, bastaki ve sondaki harf/rakam disi isaretler atilir
Private Function OzVarKey(ByVal s As String) As String
    Dim k As String
    ' Eksik deger isaretleri (n/a, -, ERROR...) birlestirilmez (tarayicida zaten bos sayilir)
    If IsMissingToken(s) Then Exit Function
    k = LCase$(Fold(s))
    Do While Len(k) > 0
        If OzVarAlnum(Left$(k, 1)) Then Exit Do
        k = Mid$(k, 2)
    Loop
    Do While Len(k) > 0
        If OzVarAlnum(Right$(k, 1)) Then Exit Do
        k = Left$(k, Len(k) - 1)
    Loop
    OzVarKey = k
End Function


Private Function OzVarAlnum(ByVal ch As String) As Boolean
    Dim a As Long
    a = AscW(ch)
    OzVarAlnum = (a >= 48 And a <= 57) Or (a >= 97 And a <= 122) Or (a >= 65 And a <= 90) Or a > 127
End Function


' Turkce kurala gore kucuk harf (I - i, I - i)
Private Function OzTrLower(ByVal s As String) As String
    s = Replace(s, "I", ChrW$(305))
    s = Replace(s, ChrW$(304), "i")
    OzTrLower = LCase$(s)
End Function


Private Function OzTrUpper(ByVal s As String) As String
    s = Replace(s, "i", ChrW$(304))
    s = Replace(s, ChrW$(305), "I")
    OzTrUpper = UCase$(s)
End Function


Private Function OzVarMixed(ByVal s As String) As Long
    If s <> OzTrUpper(s) And s <> OzTrLower(s) Then OzVarMixed = 1
End Function


Private Function OzVarTr(ByVal s As String) As Long
    Dim l As String, i As Long, ch As String
    l = OzTrLower(s)
    For i = 1 To Len(l)
        ch = Mid$(l, i, 1)
        If ch = ChrW$(231) Or ch = ChrW$(287) Or ch = ChrW$(305) Or ch = ChrW$(246) Or ch = ChrW$(351) Or ch = ChrW$(252) Then OzVarTr = OzVarTr + 1
    Next i
    If InStr(s, ChrW$(304)) > 0 And OzVarMixed(s) = 1 Then OzVarTr = OzVarTr + 1
End Function


' a, b'den iyi bir dogru yazim mi (tarayicidaki siralama: duzgun harf, Turkce karakter, siklik; esitlikte once gorulen)
Private Function OzVarBetter(ByVal a As String, ByVal na As Long, ByVal b As String, ByVal nb As Long) As Boolean
    If OzVarMixed(a) <> OzVarMixed(b) Then
        OzVarBetter = (OzVarMixed(a) > OzVarMixed(b))
    ElseIf OzVarTr(a) <> OzVarTr(b) Then
        OzVarBetter = (OzVarTr(a) > OzVarTr(b))
    Else
        OzVarBetter = (na > nb)
    End If
End Function


' ---------- Giris ----------
Public Sub X_YoneticiOzeti()
    Dim s As String, ans As Long, mz As Long, mzEx As String, nv As Long, nvEx As String, nvNotes As String, manual As Boolean, ln As Variant, nt As Long, ntEx As String
    On Error GoTo Fail
    ' Ozet sayfasinin ustunde basilirsa: o sayfa korumali ve veri degil. Excel'in Ingilizce hatasi yerine
    ' kaynak veri sayfasina gecmeyi oner (Excel denemesi, 7 Aralik).
    If Not OzFromSummary() Then Exit Sub
    ' Rapor bicimindeki sayfa (iki satir baslik, birlesik hucre, yan yana aylar) once duz tabloya cevrilir
    If Not OzDuz() Then Exit Sub
    If Not ProfileActive() Then Exit Sub
    ' Metin olarak yazilmis sayilar (754.000,00 TL): ETOPLA bunlari 0 sayar
    nt = OzTxtScan(False, ntEx)
    If nt > 0 Then
        If AskYesUI(T2(nt & TX(" h\u00FCcrede say\u0131 ya da tarih metin olarak yaz\u0131lm\u0131\u015F (\u00F6r. ") & ntEx & TX("). Excel bunlar\u0131 toplayamaz, \u00F6zet eksik \u00E7\u0131kar.") & vbCrLf & vbCrLf & TX("Sayfan\u0131n kopyas\u0131nda ger\u00E7ek say\u0131ya \u00E7evireyim mi? Senin sayfana dokunulmaz."), nt & " cells hold numbers or dates as text (e.g. " & ntEx & "). Excel cannot add them up, so the summary would be short." & vbCrLf & vbCrLf & "Convert them in a copy of the sheet? Your sheet is not touched.")) Then
            OzCopySheet
            nt = OzTxtScan(True, ntEx)
            If Not ProfileActive() Then Exit Sub
        End If
    End If
    OzRoles ""
    If oMain = 0 And oProf <> "liste" Then oProf = "liste"
    mz = OzMojScan(False, mzEx)
    nv = OzVarScan(False, nvEx, nvNotes)
    Do
        s = LX(TX("Program bu veriyi \u015F\u00F6yle okudu:")) & vbCrLf & OzRolesText() & vbCrLf & vbCrLf
        If mz > 0 Then s = s & mz & T2(TX(" h\u00FCcrede bozuk T\u00FCrk\u00E7e karakter var; \u00F6zet kurulurken onar\u0131l\u0131r. \u00D6rnek: "), " cells have broken Turkish characters; they are repaired when the summary is built. Example: ") & mzEx & vbCrLf & vbCrLf
        ' Excel denemesi (7 Aralik): "Ic Anadolu", "ic anadolu", sonda bosluklu yazim ayri bolge sayiliyordu
        If nv > 0 Then s = s & nv & T2(TX(" h\u00FCcrede ayn\u0131 de\u011Fer farkl\u0131 yaz\u0131lm\u0131\u015F; \u00F6zet kurulurken birle\u015Ftirilir. \u00D6rnek: "), " cells spell the same value differently; they are merged when the summary is built. Example: ") & nvEx & vbCrLf & vbCrLf
        If mz + nv > 0 And InStr(mPWs.Name, T2(" (temiz)", " (clean)")) = 0 And InStr(mPWs.Name, T2(TX(" (d\u00FCz)"), " (tidy)")) = 0 Then s = s & T2(TX("Senin sayfana dokunulmaz; d\u00FCzeltmeler sayfan\u0131n ""(temiz)"" adl\u0131 kopyas\u0131na yaz\u0131l\u0131r."), "Your sheet is not touched; the fixes go into a copy of it named ""(clean)"".") & vbCrLf & vbCrLf
        s = s & LX(TX("Evet: \u00F6zeti kur")) & vbCrLf & LX(TX("Hay\u0131r: d\u00FCzelteyim"))
        ans = AskThree(s)
        If ans = 1 Then Exit Do
        If ans <> 2 Then Exit Sub
        If Not OzFix() Then Exit Sub
        manual = True
    Loop
    If mz + nv > 0 Then OzCopySheet
    If mz > 0 Then mz = OzMojScan(True, mzEx)
    If mz > 0 Or nv > 0 Then
        nv = OzVarScan(True, nvEx, nvNotes)
        ' Temizlenen veriyle roller yeniden okunur (tarayici da temiz veriden okur); elle duzeltildiyse kullanicinin secimi korunur
        If Not manual Then
            If ProfileActive() Then OzRoles oProf
        End If
    End If
    If mz > 0 Then OzNoteAdd mz & T2(TX(" h\u00FCcrede bozuk T\u00FCrk\u00E7e karakter onar\u0131ld\u0131. \u00D6rnek: "), " cells had broken Turkish characters repaired. Example: ") & mzEx
    For Each ln In Split(nvNotes, vbLf)
        If Len(ln) > 0 Then OzNoteAdd CStr(ln)
    Next ln
    OzBuildSheet
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub


' Sayi/tarih sutunlarinda metin olarak duran degerler. fixIt ise gercek sayiya ya da tarihe cevrilir.
Private Function OzTxtScan(ByVal fixIt As Boolean, ByRef ex As String) As Long
    Dim c As Long, i As Long, v As Variant, s As String, dec As String, vC As Long, vD As Long, aD As Long, vt As String, cel As Object, p As Variant, dOrd As String, one() As Variant, pct As Boolean
    ex = ""
    For c = 1 To mPN
        If mPKind(c) = K_NUM Or mPKind(c) = K_DATE Then
            v = OzCol(c)
            vC = 0
            vD = 0
            aD = 0
            ReDim one(1 To UBound(v), 1 To 1)
            For i = 1 To UBound(v)
                If Not IsError(v(i)) Then one(i, 1) = v(i)
                If VarType(v(i)) = vbString Then
                    vt = DecimalVote(CStr(v(i)))
                    If vt = "," Then vC = vC + 1
                    If vt = "." Then vD = vD + 1
                    If vt = "?." Then aD = aD + 1
                End If
            Next i
            If vC > vD Or (vC = vD And aD > 0) Then dec = "," Else dec = "."
            If mPKind(c) = K_DATE Then dOrd = DateOrderOf(one, 1, UBound(v))
            For i = 1 To UBound(v)
                If VarType(v(i)) = vbString Then
                    s = CleanSpaces(CStr(v(i)))
                    If Len(s) > 0 And Not IsMissingToken(s) Then
                        If mPKind(c) = K_DATE Then p = ParseDateText(s, dOrd) Else p = ParseNum(s, dec)
                        If Not IsEmpty(p) Then
                            Set cel = mPWs.Cells(mPFirst + i - 1, mPCol1 + c - 1)
                            If Left$(CStr(cel.Formula), 1) <> "=" Then
                                OzTxtScan = OzTxtScan + 1
                                If Len(ex) = 0 Then ex = mPNames(c) & ": " & s
                                If fixIt Then
                                    pct = (Left$(s, 1) = "%" Or Right$(s, 1) = "%")
                                    If mPKind(c) = K_DATE Then
                                        cel.NumberFormat = OzDF()
                                        cel.Value = CDate(p)
                                    Else
                                        cel.NumberFormat = IIf(pct, "0""%""", "#,##0.00")
                                        cel.Value = CDbl(p)
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            Next i
        End If
    Next c
End Function


' Duzeltmeler kullanicinin sayfasina degil, yanindaki kopyaya yazilir. Zaten bizim kurdugumuz sayfaysa kopya gerekmez.
Private Sub OzCopySheet()
    Dim ws As Object, nm As String, ad As String
    If InStr(mPWs.Name, T2(" (temiz)", " (clean)")) > 0 Or InStr(mPWs.Name, T2(TX(" (d\u00FCz)"), " (tidy)")) > 0 Then Exit Sub
    Set ws = mPWs
    nm = DzSheetName(ws.Parent, ws.Name, T2(" (temiz)", " (clean)"))
    ad = ActiveCell.Address
    ws.Copy After:=ws
    ws.Parent.Worksheets(ws.Index + 1).Name = nm
    ws.Parent.Worksheets(nm).Activate
    ws.Parent.Worksheets(nm).Range(ad).Select
    Set mPWs = ws.Parent.Worksheets(nm)
End Sub


' Satirlari goster ve PDF komutlari icin sayfaya gizli bilgi (AN:AQ): veri sayfasi, satirlar, tarih ve suzgec hucreleri
Private Sub OzMeta()
    Dim k As Long
    mOS.Range("AN1").Value = "OTOPANO_OZ"
    mOS.Range("AO1").Value = "'" & mPWs.Name
    mOS.Range("AN2").Value = "'hdr"
    mOS.Range("AO2").Value = mPFirst - 1
    mOS.Range("AP2").Value = mPLast
    mOS.Range("AN3").Value = "'cols"
    mOS.Range("AO3").Value = mPCol1
    mOS.Range("AP3").Value = mPCol1 + mPN - 1
    mOS.Range("AN4").Value = "'date"
    If Len(mOzDrill) > 0 And oDate > 0 Then
        mOS.Range("AO4").Value = mPCol1 + oDate - 1
        mOS.Range("AP4").Value = "'" & mOzDrill
    End If
    For k = 1 To oNF
        mOS.Cells(4 + k, 40).Value = "'flt"
        mOS.Cells(4 + k, 41).Value = mPCol1 + oFDim(k) - 1
        mOS.Cells(4 + k, 42).Value = "'" & oFCell(k)
    Next k
    mOS.Range("AN1:AQ8").Font.Color = RGB(200, 200, 200)
End Sub


' Tek sayfa cikti: yatay A4, bir sayfaya sigdir, altbilgide kaynak ve tarih
' Girdi adlari (tarayici ciktisiyla ayni): formullerde $C$5 yerine Donem_Basi okunur
Private Sub OzInputNames()
    Dim a(1 To 5) As String, n(1 To 5) As String, k As Long, m As Long, c As Object, f As String, g As String
    If oProf <> "zaman" Or mOzNoNm Or mOzNmN = 0 Then Exit Sub
    On Error GoTo Done
    a(1) = "$C$5": n(1) = T2("Donem_Basi", "Period_Start")
    a(2) = "$E$5": n(2) = T2("Donem_Sonu", "Period_End")
    a(3) = "$G$5": n(3) = T2("Kiyas_Basi", "Compare_Start")
    a(4) = "$I$5": n(4) = T2("Kiyas_Sonu", "Compare_End")
    m = 4
    If mOS.Range("C7").Interior.Color = RGB(255, 247, 214) Then
        m = 5
        a(5) = "$C$7": n(5) = T2(LX("Hedef"), "Target")
    End If
    For k = 1 To m
        mOS.Names.Add Name:=n(k), RefersTo:="='" & Replace(mOS.Name, "'", "''") & "'!" & a(k)
    Next k
    For Each c In mOS.UsedRange.Cells
        If c.HasFormula Then
            f = c.Formula
            g = f
            For k = 1 To m
                g = OzRepRef(g, a(k), n(k))
            Next k
            If g <> f Then c.Formula = g
        End If
    Next c
Done:
    Err.Clear
End Sub


' Hucre adresini ada cevirir; onunde harf ya da _ (baska sutun/ad), arkasinda rakam (baska satir) varsa dokunmaz
Private Function OzRepRef(ByVal f As String, ByVal a As String, ByVal n As String) As String
    Dim p As Long, st As Long, o As String, pc As String, nc As String
    st = 1
    Do
        p = InStr(st, f, a, vbBinaryCompare)
        If p = 0 Then Exit Do
        pc = ""
        nc = ""
        If p > 1 Then pc = Mid$(f, p - 1, 1)
        If p + Len(a) <= Len(f) Then nc = Mid$(f, p + Len(a), 1)
        o = o & Mid$(f, st, p - st)
        If (pc Like "[A-Za-z_]") Or (nc Like "[0-9]") Then o = o & a Else o = o & n
        st = p + Len(a)
    Loop
    OzRepRef = o & Mid$(f, st)
End Function


' Ozet cumlesi uzun tek formul olmasin (tarayici ciktisiyla ayni): ust duzey & yerlerinden ~400 karakterlik
' parcalara bolunur, parcalar AJ sutununda, B3 onlari birlestirir
Private Sub OzLeadSplit()
    Dim f As String, i As Long, ch As String, d As Long, q As Boolean, cur As String, toks() As String, nT As Long
    Dim parts() As String, nP As Long, pc As String, k As Long, b As String
    On Error GoTo Done
    If Not mOS.Range("B3").HasFormula Then Exit Sub
    f = Mid$(mOS.Range("B3").Formula, 2)
    If Len(f) <= 400 Then Exit Sub
    ReDim toks(1 To 1)
    For i = 1 To Len(f)
        ch = Mid$(f, i, 1)
        If ch = """" Then q = Not q
        If Not q And ch = "(" Then d = d + 1
        If Not q And ch = ")" Then d = d - 1
        If Not q And ch = "&" And d = 0 Then
            nT = nT + 1
            ReDim Preserve toks(1 To nT)
            toks(nT) = cur
            cur = ""
        Else
            cur = cur & ch
        End If
    Next i
    nT = nT + 1
    ReDim Preserve toks(1 To nT)
    toks(nT) = cur
    ReDim parts(1 To nT)
    For k = 1 To nT
        If Len(pc) > 0 And Len(pc) + Len(toks(k)) + 1 > 400 Then
            nP = nP + 1
            parts(nP) = pc
            pc = ""
        End If
        pc = pc & IIf(Len(pc) > 0, "&", "") & toks(k)
    Next k
    If Len(pc) > 0 Then
        nP = nP + 1
        parts(nP) = pc
    End If
    If nP < 2 Then Exit Sub
    For k = 1 To nP
        mOS.Cells(3 + k, 35).Value = "'" & T2(TX("C\u00FCmle par\u00E7as\u0131 "), "Sentence part ") & k
        mOS.Cells(3 + k, 35).Font.Color = RGB(110, 108, 104)
        mOS.Cells(3 + k, 36).Formula = "=" & parts(k)
        b = b & IIf(Len(b) > 0, "&", "") & "$AJ$" & (3 + k)
    Next k
    mOS.Range("B3").Formula = "=" & b
Done:
    Err.Clear
End Sub


' Hesap sutunlari (AA:AQ) ve grafik yardimcilari (BH:DF) gruplanip gizlenir, sayfa sifresiz korunur;
' yalniz sari hucreler (donem, hedef, suzgec) yazilabilir (tarayici ciktisiyla ayni)
Private Sub OzLockUp()
    Dim c As Object
    On Error Resume Next
    mOS.Range("AA:AQ").EntireColumn.Group
    mOS.Range("BH:DF").EntireColumn.Group
    mOS.Range("AA:AQ").EntireColumn.Hidden = True
    mOS.Range("BH:DF").EntireColumn.Hidden = True
    mOS.Outline.SummaryColumn = 0
    For Each c In mOS.Range("A1:S60").Cells
        If c.Interior.Color = RGB(255, 247, 214) Then c.Locked = False
    Next c
    ' Baslik kullanicinindir: B1'e kendi basligini yazabilir
    mOS.Range("B1").Locked = False
    mOS.Protect DrawingObjects:=False, Contents:=True, Scenarios:=True, AllowFormattingColumns:=True, AllowFormattingRows:=True
    Err.Clear
End Sub


Private Sub OzPageSetup()
    On Error Resume Next
    Application.PrintCommunication = False
    With mOS.PageSetup
        .PrintArea = "$A$1:$R$55"
        .Orientation = 2
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .LeftMargin = Application.InchesToPoints(0.4)
        .RightMargin = Application.InchesToPoints(0.4)
        .TopMargin = Application.InchesToPoints(0.5)
        .BottomMargin = Application.InchesToPoints(0.6)
        .LeftFooter = TX("&8Otopano \u00B7 ") & T2("Kaynak", "Source") & ": " & Replace(mPWs.Name, "&", "&&")
        .RightFooter = "&8&D"
    End With
    Application.PrintCommunication = True
    Err.Clear
End Sub


' Onceki rapor: ayni sutun yapisi icin son ozet kayit defterinde tutulur (tarih, donem, ana sayi)
Private Sub OzMemLine()
    Dim key As String, cur As String, last As String, prev As String, p As Variant, per As String, lbl As String, v As Double, txt As String, today As String, s As String, chg As String, wbn As String
    On Error GoTo Done
    Application.Calculate
    If IsNumeric(mOS.Cells(10, 2).Value) Then v = CDbl(mOS.Cells(10, 2).Value) Else Exit Sub
    lbl = CStr(mOS.Cells(8, 2).Value)
    If Len(mOzDrill) > 0 Then per = CStr(mOS.Cells(9, 2).Value)
    If Left$(mOS.Cells(10, 2).NumberFormat, 1) = "0" And InStr(mOS.Cells(10, 2).NumberFormat, "%") > 0 Then
        txt = OzTxtPct(v)
    Else
        txt = OzTxtNum(v)
    End If
    today = Format$(Date, "yyyy-mm-dd")
    wbn = Replace(Application.ActiveWorkbook.Name, "|", "/")
    cur = today & "|" & Replace(per, "|", "/") & "|" & Replace(lbl, "|", "/") & "|" & txt & "|" & wbn & "|" & oProf & "|" & Str$(v)
    key = OzSigKey()
    last = OzRegGet(key & "_s")
    prev = OzRegGet(key & "_o")
    If Len(last) > 0 Then
        If Left$(last, 10) <> today Then prev = last
    End If
    OzRegSet key & "_s", cur
    If Len(prev) > 0 Then OzRegSet key & "_o", prev
    If Len(prev) = 0 Then Exit Sub
    p = Split(prev, "|")
    If UBound(p) < 6 Then Exit Sub
    If CStr(p(5)) <> oProf Then Exit Sub
    If Val(CStr(p(6))) <> 0 And Abs(Val(CStr(p(6))) - v) > 0.0000001 Then chg = " (" & OzTxtPct(v / Val(CStr(p(6))) - 1) & ")"
    s = Mid$(CStr(p(0)), 9, 2) & "." & Mid$(CStr(p(0)), 6, 2) & "." & Left$(CStr(p(0)), 4)
    If OtoEN() Then s = Mid$(CStr(p(0)), 9, 2) & "/" & Mid$(CStr(p(0)), 6, 2) & "/" & Left$(CStr(p(0)), 4)
    If CStr(p(4)) <> wbn Then s = s & ", " & CStr(p(4))
    If OtoEN() Then
        s = "Last time (" & s & "): " & CStr(p(2)) & " " & CStr(p(3)) & IIf(Len(CStr(p(1))) > 0, " for " & CStr(p(1)), "") & ". Now: " & txt & IIf(Len(per) > 0, " for " & per, "") & chg & "."
    Else
        s = TX("Ge\u00E7en sefer (") & s & "): " & IIf(Len(CStr(p(1))) > 0, CStr(p(1)) & TX(" i\u00E7in "), "") & CStr(p(2)) & " " & CStr(p(3)) & TX(". \u015Eimdi: ") & IIf(Len(per) > 0, per & TX(" i\u00E7in "), "") & txt & chg & "."
    End If
    mOS.Range("B19").Value = "'" & s
    mOS.Range("B19").Font.Color = RGB(82, 81, 78)
Done:
    Err.Clear
End Sub


Private Function OzRegGet(ByVal k As String) As String
    Dim p As Long, q As Long
    On Error Resume Next
    OzRegGet = GetSetting("Otopano", "OzGecmis", k, "")
    If Err.Number <> 0 Then
        Err.Clear
        OzRegGet = ""
        p = InStr(mOzReg, vbLf & k & Chr$(1))
        If p > 0 Then
            p = p + Len(k) + 2
            q = InStr(p, mOzReg, vbLf)
            If q = 0 Then q = Len(mOzReg) + 1
            OzRegGet = Mid$(mOzReg, p, q - p)
        End If
    End If
End Function


Public Sub OzRegSet(ByVal k As String, ByVal v As String)
    Dim p As Long, q As Long
    On Error Resume Next
    SaveSetting "Otopano", "OzGecmis", k, v
    If Err.Number <> 0 Then
        Err.Clear
        p = InStr(mOzReg, vbLf & k & Chr$(1))
        If p > 0 Then
            q = InStr(p + 1, mOzReg, vbLf)
            If q = 0 Then q = Len(mOzReg) + 1
            mOzReg = Left$(mOzReg, p - 1) & Mid$(mOzReg, q)
        End If
        mOzReg = mOzReg & vbLf & k & Chr$(1) & Replace(v, vbLf, " ")
    End If
End Sub


' Hucre degeri tarih mi (Excel Date dondurur, formul sonucu sayi olabilir)
Private Function OzDateVal(ByVal v As Variant, ByRef d As Double) As Boolean
    If IsDate(v) Then
        d = CDbl(CDate(v))
        OzDateVal = True
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 0 Then
            d = CDbl(v)
            OzDateVal = True
        End If
    End If
End Function


' Etkin sayfa bir ozet sayfasiysa kaynak veri sayfasina gecilir; gecilemezse anlasilir uyari verilir.
' Dondurdugu deger: ozet kurmaya devam edilsin mi.
Private Function OzFromSummary() As Boolean
    Dim src As String, ws As Object
    OzFromSummary = True
    If Not OzIsSheet(ActiveSheet) Then Exit Function
    OzFromSummary = False
    src = CStr(ActiveSheet.Range("AO1").Value)
    On Error Resume Next
    Set ws = ActiveWorkbook.Worksheets(src)
    On Error GoTo 0
    If ws Is Nothing Then
        Say T2(TX("Bu sayfa Otopano'nun y\u00F6netici \u00F6zeti; korumal\u0131 ve veri i\u00E7ermiyor. \u00D6zeti kurmak i\u00E7in veri sayfas\u0131na ge\u00E7ip Otomatik tasarla'ya yeniden bas."), "This sheet is an Otopano executive summary; it is protected and holds no data. Go to the data sheet and press Auto design again.")
        Exit Function
    End If
    If Not AskYesUI(T2(TX("Bu sayfa Otopano'nun y\u00F6netici \u00F6zeti; korumal\u0131 ve veri i\u00E7ermiyor.") & vbCrLf & TX("\u00D6zet """) & src & TX(""" sayfas\u0131ndaki veriden kurulur. O sayfaya ge\u00E7ip \u00F6zeti yeniden kuray\u0131m m\u0131?"), "This sheet is an Otopano executive summary; it is protected and holds no data." & vbCrLf & "The summary is built from the data on """ & src & """. Go there and rebuild the summary?")) Then Exit Function
    ws.Activate
    OzFromSummary = True
End Function


' Etkin sayfa bir Otopano ozeti mi
Private Function OzIsSheet(ByVal ws As Object) As Boolean
    On Error Resume Next
    OzIsSheet = (CStr(ws.Range("AN1").Value) = "OTOPANO_OZ")
    Err.Clear
End Function


' Ozetin dayandigi satirlar: veri sayfasinda ozet donemine ve sari suzgeclere gore otomatik suzgec
Public Sub X_OzetSatirlar()
    Dim os As Object, ws As Object, rng As Object, hdr As Long, lastR As Long, c1 As Long, c2 As Long, dc As Long, k As Long, fc As Long, v As Variant, d1 As Double, d2 As Double, n As Long, md As String
    On Error GoTo Fail
    Set os = ActiveSheet
    If Not OzIsSheet(os) Then
        Say T2(TX("\u00D6nce bir \u00F6zet sayfas\u0131 a\u00E7 (Otopano > \u00D6zet > Otomatik tasarla ile kurulan sayfa)."), "Open a summary sheet first (one built with Otopano > Summary > Auto design).")
        Exit Sub
    End If
    Set ws = os.Parent.Worksheets(CStr(os.Range("AO1").Value))
    hdr = CLng(os.Range("AO2").Value)
    lastR = CLng(os.Range("AP2").Value)
    c1 = CLng(os.Range("AO3").Value)
    c2 = CLng(os.Range("AP3").Value)
    ' Ozet kurulduktan sonra eklenen satirlar da suzulsun
    For k = c1 To c2
        If ws.Cells(ws.Rows.Count, k).End(-4162).Row > lastR Then lastR = ws.Cells(ws.Rows.Count, k).End(-4162).Row
    Next k
    Set rng = ws.Range(ws.Cells(hdr, c1), ws.Cells(lastR, c2))
    If ws.AutoFilterMode Then ws.AutoFilterMode = False
    rng.AutoFilter
    md = CStr(os.Range("AP4").Value)
    dc = CLng(Val(CStr(os.Range("AO4").Value)))
    If dc > 0 And OzDateVal(os.Range("C5").Value, d1) Then
        If md = "per" And OzDateVal(os.Range("E5").Value, d2) Then
            d2 = Int(d2)
        Else
            d2 = Int(d1) + 1
        End If
        d1 = Int(d1)
        rng.AutoFilter Field:=dc - c1 + 1, Criteria1:=">=" & CLng(d1), Operator:=1, Criteria2:="<" & CLng(d2)
    End If
    For k = 1 To 3
        If CStr(os.Cells(4 + k, 40).Value) = "flt" Then
            fc = CLng(os.Cells(4 + k, 41).Value)
            v = os.Range(CStr(os.Cells(4 + k, 42).Value)).Value
            If CStr(v) <> OzAll() And Len(CStr(v)) > 0 Then rng.AutoFilter Field:=fc - c1 + 1, Criteria1:="=" & CStr(v)
        End If
    Next k
    ws.Activate
    On Error Resume Next
    n = rng.Columns(1).SpecialCells(12).Count - 1
    On Error GoTo Fail
    Say T2(TX("\u00D6zetin dayand\u0131\u011F\u0131 ") & n & TX(" sat\u0131r s\u00FCz\u00FCld\u00FC (") & ws.Name & TX(" sayfas\u0131). S\u00FCzgeci kald\u0131rmak i\u00E7in Veri > Temizle."), n & " rows behind the summary are filtered (" & ws.Name & " sheet). To remove the filter: Data > Clear.")
    Exit Sub
Fail:
    Oops
End Sub


' Ozet sayfasini tek sayfalik PDF olarak kaydeder
Public Sub X_OzetPdf()
    Dim os As Object, f As Variant, base As String
    On Error GoTo Fail
    Set os = ActiveSheet
    If Not OzIsSheet(os) Then
        Say T2(TX("\u00D6nce bir \u00F6zet sayfas\u0131 a\u00E7 (Otopano > \u00D6zet > Otomatik tasarla ile kurulan sayfa)."), "Open a summary sheet first (one built with Otopano > Summary > Auto design).")
        Exit Sub
    End If
    base = os.Parent.Name
    If InStrRev(base, ".") > 1 Then base = Left$(base, InStrRev(base, ".") - 1)
    f = Application.GetSaveAsFilename(InitialFileName:=base & " - " & os.Name & ".pdf", FileFilter:="PDF (*.pdf), *.pdf")
    If VarType(f) = vbBoolean Then Exit Sub
    OzPdfTo os, CStr(f), True
    Exit Sub
Fail:
    Oops
End Sub


Public Sub OzPdfTo(ByVal os As Object, ByVal path As String, ByVal openIt As Boolean)
    os.ExportAsFixedFormat Type:=0, Filename:=path, Quality:=0, IncludeDocProperties:=False, IgnorePrintAreas:=False, OpenAfterPublish:=openIt
End Sub


' Ozet sayfasini kurar (otomatik ya da sablondan)
Private Sub OzBuildSheet()
    On Error GoTo Fail
    OzFindTotals
    Application.ScreenUpdating = False
    Set mOS = NewReport(LX(TX("Y\u00F6netici \u00F6zeti")))
    mOzNmN = 0
    mOzLastNm = ""
    mOzNoNm = False
    mOS.Cells.Font.Size = 11
    mOS.Columns("A").ColumnWidth = 2
    If Len(oTplName) > 0 Then
        mOS.Range("B1").Value = "'" & oTplName
    Else
        mOS.Range("B1").Value = "'" & IIf(oProf = "stok", LX(TX("Durum \u00F6zeti")), LX(TX("Y\u00F6netici \u00F6zeti")))
    End If
    mOS.Range("B1").Font.Size = 18
    mOS.Range("B1").Font.Bold = True
    If Len(oTplName) > 0 Then
        mOS.Range("B2").Value = LX(TX("'\u015Eablon: ")) & oTplName & oTplInfo & LX(". Kaynak: ") & mPWs.Name
    Else
        mOS.Range("B2").Value = LX(TX("'Program bu veriyi \u015F\u00F6yle okudu: ")) & OzRolesText() & ". " & IIf(Len(oNotes) > 0, LX(TX("Program \u015Funlar\u0131 fark etti: ")) & oNotes & " ", "") & LX("Kaynak: ") & mPWs.Name
    End If
    mOS.Range("B2").Font.Color = RGB(110, 108, 104)
    mOzAlertRow = 14
    mOS.Range("B13").Value = LX("'Dikkat edilecekler")
    mOS.Range("B13").Font.Bold = True
    mOS.Range("B13").Font.Size = 12
    If oNOut > 0 Then
        ' $B$4: Haric / Dahil secimi; formuller bu hucreye bakar
        mOS.Range("B4").Value = "'" & T2(TX("Hari\u00E7"), "Excluded")
        mOS.Range("B4").Interior.Color = RGB(255, 247, 214)
        ' Gercek Excel'de OzLockUp renge bakarak bu hucreyi acmadi (3 Aralik denemesi); acikca acilir
        mOS.Range("B4").Locked = False
        mOS.Range("AQ10").Value = "'" & T2(TX("Hari\u00E7"), "Excluded")
        mOS.Range("AQ11").Value = "'" & OzOutIn()
        On Error Resume Next
        mOS.Range("B4").Validation.Delete
        mOS.Range("B4").Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$AQ$10:$AQ$11"
        Err.Clear
        On Error GoTo Fail
        mOS.Range("C4").Value = "'" & IIf(oNSkip > 0, oNSkip & T2(LX(TX(" ara toplam sat\u0131r\u0131 (Toplam, Genel toplam) hesaba kat\u0131lmad\u0131. ")), " subtotal rows (Total, Grand total) were left out. "), "") & OzOutNote() & T2(TX(" Katmak i\u00E7in soldaki sar\u0131 h\u00FCcreyi Dahil yap."), " To include them, set the yellow cell on the left to Included.")
        ' Not uzun: K4'teki suzgec notuyla cakismasin diye C4:J4 birlesik ve kaydirmali
        With mOS.Range("C4:J4")
            .Merge
            .WrapText = True
            .VerticalAlignment = -4160
            .Font.Size = 9
        End With
        mOS.Rows(4).RowHeight = 36
    ElseIf oNSkip > 0 Then
        mOS.Range("B4").Value = "'" & oNSkip & LX(TX(" ara toplam sat\u0131r\u0131 (Toplam, Genel toplam) hesaba kat\u0131lmad\u0131."))
    End If
    mOS.Range("F13").Value = "'" & T2(TX("Kart\u0131n alt\u0131ndaki Hesap sat\u0131r\u0131 say\u0131n\u0131n nas\u0131l bulundu\u011Funu s\u00F6yler. Sat\u0131rlar\u0131 g\u00F6rmek i\u00E7in: Otopano > \u00D6zet > Sat\u0131rlar\u0131 g\u00F6ster."), "The Calc line under each card says how the number was found. To see the rows: Otopano > Summary > Show rows.")
    mOS.Range("F13").Font.Color = RGB(110, 108, 104)
    mOzDrill = ""
    Select Case oProf
        Case "stok": OzStok
        Case "zaman": OzZaman
        Case Else: OzListe
    End Select
    If mOzAlertRow = 14 Then
        mOS.Range("C14").Value = LX(TX("'E\u015Fi\u011Fi a\u015Fan bir durum yok."))
    End If
    With mOS.Range("B3:P3")
        .Merge
        .WrapText = True
        .VerticalAlignment = -4160
        .Font.Size = 13
    End With
    mOS.Rows(3).RowHeight = 54
    ' Kart satirlari iki satirlik yaziya yer acar; donem etiketleri kaydirilir
    mOS.Rows(5).RowHeight = 30
    mOS.Range("B5:I5").WrapText = True
    mOS.Range("B5:I5").VerticalAlignment = -4108
    mOS.Range("B5,D5,F5,H5,K5,N5,Q5").Font.Size = 9
    mOS.Range("K5,N5,Q5").WrapText = True
    mOS.Range("K5:S5").VerticalAlignment = -4108
    mOS.Rows(8).RowHeight = 30
    mOS.Rows(9).RowHeight = 28
    mOS.Rows(11).RowHeight = 30
    mOS.Rows(12).RowHeight = 26
    With mOS.Range("B2:P2")
        .Merge
        .WrapText = True
        .VerticalAlignment = -4160
    End With
    mOS.Rows(2).RowHeight = 30
    OzInputNames
    OzLeadSplit
    OzMeta
    OzPageSetup
    OzMemLine
    OzLockUp
    mOS.Activate
    mOS.Range("A1").Select
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub


' ---------- Hareket verisi ----------
' Donem basina yazilmis tarihlerin tanesi: yil, ceyrek ya da ay
Private Function OzFloor(ByRef dv As Variant, ByVal span As Double) As String
    Dim i As Long, x As Double, m(1 To 12) As Boolean, nM As Long, q As Boolean, y As Boolean, all As Object, nA As Long
    Set all = NewSet()
    q = True
    y = True
    For i = 1 To oRows
        If OzNum(dv(i), x) Then
            If IndexGet(all, CStr(Int(x))) = 0 Then
                IndexPut all, CStr(Int(x)), 1
                nA = nA + 1
            End If
            If Not m(Month(CDate(Int(x)))) Then
                m(Month(CDate(Int(x)))) = True
                nM = nM + 1
                If Month(CDate(Int(x))) <> 1 Then y = False
                If Month(CDate(Int(x))) Mod 3 <> 1 Then q = False
            End If
        End If
    Next i
    If y Then
        OzFloor = "year"
    ElseIf q And nA >= 3 And (nM > 2 Or InStr(mPWs.Name, T2(TX(" (d\u00FCz)"), " (tidy)")) > 0) Then
        OzFloor = "quarter"
    ElseIf span > 3000 Then
        OzFloor = "quarter"
    Else
        OzFloor = "month"
    End If
End Function

Private Function OzMonthName(ByVal m As Long) As String
    OzMonthName = Split(T2(TX("Ocak,\u015Eubat,Mart,Nisan,May\u0131s,Haziran,Temmuz,A\u011Fustos,Eyl\u00FCl,Ekim,Kas\u0131m,Aral\u0131k"), "January,February,March,April,May,June,July,August,September,October,November,December"), ",")(m - 1)
End Function

Private Sub OzZaman()
    Dim dv As Variant, mv As Variant, tv As Variant, i As Long, x As Double, y As Double, mn As Double, mx As Double, nNum As Long, stamped As Boolean, g As String
    Dim ps() As Double, nP As Long, cur As Double, e As Long, pIdx As Long, cmpWord As String, tol As Double, k As Long, j As Long
    Dim dRef As String, mRef As String, tRef As String, curC As String, prevC As String, nm As String, f As String, card As Long, note As String, curB As String, prevB As String
    Dim manX As Boolean, hs As String, rw As String, sfx As String, tidy As Boolean, hasP As Boolean, ytd0 As Long
    dv = OzCol(oDate)
    mn = 1E+300
    mx = -1E+300
    stamped = True
    For i = 1 To oRows
        If OzNum(dv(i), x) Then
            nNum = nNum + 1
            If x < mn Then mn = x
            If x > mx Then mx = x
            If Day(CDate(Int(x))) <> 1 Then stamped = False
        End If
    Next i
    If nNum < oRows * 0.5 Then
        mOS.Range("B4").Value = "'" & OzNm(oDate) & LX(TX(" s\u00FCtunu tarih olarak okunamad\u0131 (metin olabilir). \u00D6zet tarihsiz kuruldu; \u00F6nce Tarih: d\u00FCzelt komutunu dene."))
        OzListe
        Exit Sub
    End If
    If mx - mn <= 45 Then
        g = "day"
    ElseIf mx - mn <= 120 Then
        g = "week"
    Else
        g = "month"
    End If
    ' Tarihler hep donem basiysa veri o tanede toplanmistir: aylik tablo haftaya bolunmez
    If stamped And mx > mn Then g = OzFloor(dv, mx - mn)
    tidy = (InStr(mPWs.Name, T2(TX(" (d\u00FCz)"), " (tidy)")) > 0)
    cur = OzPStart(mn, g)
    Do While cur <= mx And nP < 1500
        ' Rapordan cevrilen tabloda hic yazmayan donem sifir degil, yoktur
        hasP = True
        If tidy Then
            hasP = False
            For i = 1 To oRows
                If OzNum(dv(i), x) Then
                    If OzPStart(x, g) = cur Then
                        hasP = True
                        Exit For
                    End If
                End If
            Next i
        End If
        If hasP Then
            nP = nP + 1
            ReDim Preserve ps(1 To nP)
            ps(nP) = cur
        End If
        cur = OzPNext(cur, g)
    Loop
    e = nP
    If g = "month" Then tol = 3 Else tol = 1
    If g <> "day" And Not stamped And e > 1 Then
        If OzPNext(ps(e), g) - 1 - mx > tol Then
            note = LX(TX("Son d\u00F6nem hen\u00FCz tamamlanmad\u0131\u011F\u0131 i\u00E7in \u00F6zet bir \u00F6nceki d\u00F6nem \u00FCzerinden."))
            e = e - 1
        End If
    End If
    ' Gecen yilin ayni donemi tarihten bulunur: arada olmayan donemler sirayi kaydirmaz
    If g = "month" Or g = "quarter" Then
        For i = 1 To e
            If ps(i) = CDbl(DateSerial(Year(CDate(ps(e))) - 1, Month(CDate(ps(e))), 1)) Then pIdx = i
        Next i
    End If
    If pIdx > 0 Then
        cmpWord = IIf(g = "quarter", T2(TX("Ge\u00E7en y\u0131l\u0131n ayn\u0131 \u00E7eyre\u011Fine"), "the same quarter last year"), T2(LX(TX("Ge\u00E7en y\u0131l\u0131n ayn\u0131 ay\u0131na")), "the same month last year"))
    ElseIf e > 1 Then
        pIdx = e - 1
        If g = "year" Then
            cmpWord = T2(TX("\u00D6nceki y\u0131la"), "the previous year")
        ElseIf g = "quarter" Then
            cmpWord = T2(TX("\u00D6nceki \u00E7eyre\u011Fe"), "the previous quarter")
        ElseIf g = "month" Then
            cmpWord = T2(LX(TX("\u00D6nceki aya")), "the previous month")
        ElseIf g = "week" Then
            cmpWord = T2(LX(TX("\u00D6nceki haftaya")), "the previous week")
        Else
            cmpWord = T2(LX(TX("\u00D6nceki g\u00FCne")), "the previous day")
        End If
    End If
    dRef = OzSrc(oDate)
    If oMain > 0 Then mRef = OzSrc(oMain)
    If oTgt > 0 Then tRef = OzSrc(oTgt)
    If oMain > 0 Then nm = mPNames(oMain) Else nm = LX(TX("Kay\u0131t say\u0131s\u0131"))
    ' Donem girisleri
    mOzDrill = "per"
    mOS.Range("B5").Value = LX(TX("'D\u00F6nem ba\u015F\u0131"))
    mOS.Range("C5").Value = CDate(ps(e))
    mOS.Range("D5").Value = "'" & T2(LX(TX("D\u00F6nem sonu (hari\u00E7)")), "Period end (excl.)")
    mOS.Range("E5").Formula = OzNextF("$C$5", g)
    mOS.Range("F5").Value = "'" & T2(LX(TX("K\u0131yas ba\u015F\u0131")), "Compare start")
    If pIdx > 0 Then mOS.Range("G5").Value = CDate(ps(pIdx))
    mOS.Range("H5").Value = "'" & T2(LX(TX("K\u0131yas sonu (hari\u00E7)")), "Compare end (excl.)")
    mOS.Range("I5").Formula = OzNextF("$G$5", g)
    mOS.Range("C5").NumberFormat = OzDF()
    mOS.Range("E5").NumberFormat = OzDF()
    mOS.Range("G5").NumberFormat = OzDF()
    mOS.Range("I5").NumberFormat = OzDF()
    mOS.Range("C5").Interior.Color = RGB(255, 247, 214)
    mOS.Range("G5").Interior.Color = RGB(255, 247, 214)
    mOS.Range("B6").Value = LX(TX("'Sar\u0131 h\u00FCcrelere ba\u015Fka bir tarih yazarsan kartlar, c\u00FCmle ve tablolar o d\u00F6neme g\u00F6re yeniden hesaplan\u0131r. ")) & note
    mOS.Range("B6").Font.Color = RGB(110, 108, 104)
    OzFilters
    curB = PerCrit(dRef, "$C$5", "$E$5")
    prevB = PerCrit(dRef, "$G$5", "$I$5")
    curC = curB & OzFS(0)
    prevC = prevB & OzFS(0)
    ' Yardimci hucreler (AA:AB)
    mOS.Range("AA4").Value = LX("'Hesap")
    mOS.Range("AA5").Value = LX(TX("'Bu d\u00F6nem"))
    mOS.Range("AB5").Formula = "=" & ValF(mRef, oAgg, curC)
    mOS.Range("AA6").Value = LX(TX("'K\u0131yas d\u00F6nemi"))
    If pIdx > 0 Then
        mOS.Range("AB6").Formula = "=" & ValF(mRef, oAgg, prevC)
    Else
        mOS.Range("AB6").Value = 0
    End If
    mOS.Range("AA7").Value = "'Plan"
    ' Plan sutunu yoksa elle hedef: sari hucre
    manX = (oTgt = 0 And oMain > 0 And oAgg = "sum")
    If oTgt > 0 Then
        mOS.Range("AB7").Formula = "=SUMIFS(" & tRef & "," & curC & ")"
    ElseIf manX Then
        mOS.Range("AB7").Formula = "=N($C$7)"
        mOS.Range("B7").Value = "'" & T2(LX("Hedef"), "Target")
        mOS.Range("C7").Interior.Color = RGB(255, 247, 214)
        mOS.Range("C7").NumberFormat = "#,##0"
        mOS.Range("D7").Value = "'" & T2(TX("\u0130ste\u011Fe ba\u011Fl\u0131: bu d\u00F6nemin hedefini sar\u0131 h\u00FCcreye yazarsan kart ve c\u00FCmle hedefe g\u00F6re hesaplan\u0131r."), "Optional: type this period's target in the yellow cell and the card and sentence compare against it.")
        mOS.Range("D7").Font.Color = RGB(110, 108, 104)
    Else
        mOS.Range("AB7").Value = 0
    End If
    hs = T2("Hesap: ", "Calc: ")
    rw = T2(LX(TX(" sat\u0131r")), " rows")
    mOS.Range("AA8").Value = LX(TX("'Y\u0131lba\u015F\u0131ndan beri"))
    mOS.Range("AB8").Formula = "=" & ValF(mRef, oAgg, PerCrit(dRef, "DATE(YEAR($C$5),1,1)", "$E$5") & OzFS(0))
    mOS.Range("AA9").Value = LX(TX("'Ge\u00E7en y\u0131l ayn\u0131 d\u00F6nem"))
    mOS.Range("AB9").Formula = "=" & ValF(mRef, oAgg, PerCrit(dRef, "DATE(YEAR($C$5)-1,1,1)", "EDATE($E$5,-12)") & OzFS(0))
    ' Kartlar
    card = 1
    OzCard card, nm & IIf(oAgg = "mean", LX(" (ortalama)"), ""), "=" & OzFD("$C$5", g), "=$AB$5", "#,##0", IIf(pIdx > 0, OzDelta("$AB$5", "$AB$6", OzVS(cmpWord)), "")
    sfx = ""
    If oMain > 0 Then
        If oAgg = "mean" Then
            sfx = T2(", " & OzQ(nm) & LX(TX(" ortalamas\u0131")), ", average of " & OzQ(nm))
        Else
            sfx = T2(", " & OzQ(nm) & TX(" toplam\u0131"), ", sum of " & OzQ(nm))
        End If
    End If
    OzCalc card, "=""" & hs & """&COUNTIFS(" & curC & ")&""" & rw & sfx & """"
    For k = 1 To oNR
        If card < 5 Then
            card = card + 1
            j = 15 + (k - 1) * 4
            mOS.Cells(j, 27).Value = "'" & oRLab(k) & LX(TX(" (pay, bu d\u00F6nem)"))
            mOS.Cells(j, 28).Formula = "=SUMIFS(" & OzSrc(oRNum(k)) & "," & curC & ")"
            mOS.Cells(j + 1, 27).Value = "'" & oRLab(k) & LX(TX(" (payda, bu d\u00F6nem)"))
            mOS.Cells(j + 1, 28).Formula = "=SUMIFS(" & OzSrc(oRDen(k)) & "," & curC & ")"
            mOS.Cells(j, 29).Formula = "=IF(N(" & OA(j + 1, 28) & ")=0,0," & OA(j, 28) & "/" & OA(j + 1, 28) & ")"
            If pIdx > 0 Then
                mOS.Cells(j + 2, 27).Value = "'" & oRLab(k) & LX(TX(" (pay, k\u0131yas)"))
                mOS.Cells(j + 2, 28).Formula = "=SUMIFS(" & OzSrc(oRNum(k)) & "," & prevC & ")"
                mOS.Cells(j + 3, 27).Value = "'" & oRLab(k) & LX(TX(" (payda, k\u0131yas)"))
                mOS.Cells(j + 3, 28).Formula = "=SUMIFS(" & OzSrc(oRDen(k)) & "," & prevC & ")"
                mOS.Cells(j + 1, 29).Formula = "=IF(N(" & OA(j + 3, 28) & ")=0,0," & OA(j + 2, 28) & "/" & OA(j + 3, 28) & ")"
            End If
            If oRPct(k) Then
                OzCard card, oRLab(k), "=" & OzFD("$C$5", g), "=" & OA(j, 29), "0.00%", IIf(pIdx > 0, "=IF(N(" & OA(j + 1, 29) & ")=0,"""",IF(" & OA(j, 29) & ">=" & OA(j + 1, 29) & TX(",""\u25B2 "",""\u25BC "")&FIXED(ABS(") & OA(j, 29) & "-" & OA(j + 1, 29) & ")*100,2)&""" & T2(LX(" puan "), " pts ") & OzVS(cmpWord) & """)", "")
            Else
                OzCard card, oRLab(k), "=" & OzFD("$C$5", g), "=" & OA(j, 29), "#,##0.00", IIf(pIdx > 0, OzDelta(OA(j, 29), OA(j + 1, 29), OzVS(cmpWord)), "")
            End If
            OzCalc card, "=""" & hs & OzQ(mPNames(oRNum(k))) & T2(TX(" toplam\u0131 \u00F7 "), TX(" sum \u00F7 ")) & OzQ(mPNames(oRDen(k))) & T2(TX(" toplam\u0131, "), " sum, ") & """&COUNTIFS(" & curC & ")&""" & rw & """"
        End If
    Next k
    If oTgt > 0 And card < 5 Then
        card = card + 1
        OzCalc card, hs & OzQ(nm) & T2(TX(" toplam\u0131 \u00F7 "), TX(" sum \u00F7 ")) & OzQ(mPNames(oTgt)) & T2(TX(" toplam\u0131"), " sum")
        OzCard card, nm & " / " & mPNames(oTgt), "=" & OzFD("$C$5", g), "=IF(N($AB$7)=0,"""",$AB$5/$AB$7)", "0.0%", "=IF(N($AB$7)=0,"""",""" & T2(Replace(mPNames(oTgt), """", "") & " ile fark ", "Gap to " & Replace(mPNames(oTgt), """", "") & " ") & """&" & OzFSN("$AB$5-$AB$7") & ")"
    End If
    ytd0 = 1
    If tidy Then
        For i = e To 1 Step -1
            If Year(CDate(ps(i))) = Year(CDate(ps(e))) Then ytd0 = Month(CDate(ps(i)))
        Next i
    End If
    If oAgg = "sum" And g <> "day" And g <> "year" And card < 5 Then
        card = card + 1
        OzCalc card, "=""" & hs & """&COUNTIFS(" & PerCrit(dRef, "DATE(YEAR($C$5),1,1)", "$E$5") & OzFS(0) & ")&""" & rw & IIf(oMain > 0, T2(", " & OzQ(nm) & TX(" toplam\u0131"), ", sum of " & OzQ(nm)), "") & """"
        OzCard card, LX(TX("Y\u0131lba\u015F\u0131ndan beri")), "=""" & OzMonthName(ytd0) & TX(" \u2013 ""&") & OzFD("$C$5", "month"), "=$AB$8", "#,##0", IIf(mn <= CDbl(DateSerial(Year(CDate(ps(e))) - 1, 1, 1)), OzDelta("$AB$8", "$AB$9", T2(LX(TX("ge\u00E7en y\u0131l\u0131n ayn\u0131 d\u00F6nemine g\u00F6re")), "vs the same period last year")), "")
    End If
    For k = 1 To oNX
        If card < 5 Then
            card = card + 1
            mOS.Cells(5 + 4 + k, 27).Value = "'" & mPNames(oExtra(k))
            mOS.Cells(5 + 4 + k, 28).Formula = "=" & ValF(OzSrc(oExtra(k)), oXAgg(k), curC)
            mOS.Cells(5 + 6 + k, 27).Value = "'" & mPNames(oExtra(k)) & T2(LX(TX(" k\u0131yas")), " comparison")
            If pIdx > 0 Then mOS.Cells(5 + 6 + k, 28).Formula = "=" & ValF(OzSrc(oExtra(k)), oXAgg(k), prevC)
            OzCard card, mPNames(oExtra(k)) & IIf(oXAgg(k) = "mean", LX(" (ortalama)"), ""), "=" & OzFD("$C$5", g), "=" & OA(9 + k, 28), OzNF(oExtra(k), oXAgg(k)), IIf(pIdx > 0, OzDelta(OA(9 + k, 28), OA(11 + k, 28), OzVS(cmpWord)), "")
            If oXAgg(k) = "mean" Then
                OzCalc card, "=""" & hs & """&COUNTIFS(" & curC & ")&""" & rw & T2(", " & OzQ(mPNames(oExtra(k))) & LX(TX(" ortalamas\u0131")), ", average of " & OzQ(mPNames(oExtra(k)))) & """"
            Else
                OzCalc card, "=""" & hs & """&COUNTIFS(" & curC & ")&""" & rw & T2(", " & OzQ(mPNames(oExtra(k))) & TX(" toplam\u0131"), ", sum of " & OzQ(mPNames(oExtra(k)))) & """"
            End If
        End If
    Next k
    ' Elle hedef karti en sonda: yer varsa (diger kartlari itmesin)
    If manX And card < 5 Then
        card = card + 1
        OzCard card, nm & " / " & T2(LX("Hedef"), "Target"), "=" & OzFD("$C$5", g), "=IF(N($AB$7)=0,"""",$AB$5/$AB$7)", "0.0%", "=IF(N($AB$7)=0,""" & T2(TX("Hedefi sar\u0131 h\u00FCcreye yaz"), "Type the target in the yellow cell") & """,IF($AB$5<$AB$7,""" & T2("Hedefe kalan ", "Left to target ") & """&" & OzFN("($AB$7-$AB$5)") & ",""" & T2(TX("Hedefin \u00FCst\u00FCnde "), "Above target by ") & """&" & OzFN("($AB$5-$AB$7)") & "))"
        OzCalc card, hs & OzQ(nm) & T2(TX(" toplam\u0131 \u00F7 sar\u0131 Hedef h\u00FCcresi"), TX(" sum \u00F7 the yellow Target cell"))
    End If
    ' Egilim tablosu (son 24 donem)
    Dim r0 As Long, first As Long, nT As Long
    r0 = 57
    first = e - 23
    If first < 1 Then first = 1
    mOS.Cells(r0 - 1, 13).Value = LX(TX("'E\u011Filim"))
    mOS.Cells(r0 - 1, 13).Font.Bold = True
    mOS.Cells(r0, 13).Value = LX(TX("'D\u00F6nem"))
    mOS.Cells(r0, 14).Value = "'" & nm
    If oTgt > 0 Then mOS.Cells(r0, 15).Value = "'" & mPNames(oTgt)
    For i = first To e
        nT = nT + 1
        mOS.Cells(r0 + nT, 13).Value = CDate(ps(i))
        mOS.Cells(r0 + nT, 13).NumberFormat = OzDF()
        f = PerCrit(dRef, OA(r0 + nT, 13), Mid$(OzNextF(OA(r0 + nT, 13), g), 2)) & OzFS(0)
        mOS.Cells(r0 + nT, 14).Formula = "=" & ValF(mRef, oAgg, f)
        mOS.Cells(r0 + nT, 14).NumberFormat = "#,##0"
        If oTgt > 0 Then
            mOS.Cells(r0 + nT, 15).Formula = "=SUMIFS(" & tRef & "," & f & ")"
            mOS.Cells(r0 + nT, 15).NumberFormat = "#,##0"
        End If
    Next i
    mOS.Range(mOS.Cells(r0, 13), mOS.Cells(r0, 15)).Font.Bold = True
    Dim y2 As Object
    Set y2 = Nothing
    If oTgt > 0 Then Set y2 = mOS.Range(mOS.Cells(r0 + 1, 15), mOS.Cells(r0 + nT, 15))
    Dim c0 As Long
    For i = 1 To nT
        mOS.Cells(r0 + i, 16).Formula = "=" & OzFD(OA(r0 + i, 13), g)
    Next i
    mOS.Cells(r0, 16).Value = "'" & T2(LX("Etiket"), "Label")
    c0 = 1
    If nT > 13 Then c0 = nT - 12
    Set y2 = Nothing
    If oTgt > 0 Then Set y2 = mOS.Range(mOS.Cells(r0 + c0, 15), mOS.Cells(r0 + nT, 15))
    OzChart 4, 20, 2, 36, 9, IIf(g = "year", LX(TX("Y\u0131ll\u0131k ")), IIf(g = "quarter", LX(TX("\u00C7eyreklik ")), IIf(g = "month", LX(TX("Ayl\u0131k ")), IIf(g = "week", LX(TX("Haftal\u0131k ")), LX(TX("G\u00FCnl\u00FCk ")))))) & nm, mOS.Range(mOS.Cells(r0 + c0, 16), mOS.Cells(r0 + nT, 16)), mOS.Range(mOS.Cells(r0 + c0, 14), mOS.Cells(r0 + nT, 14)), y2, OzNm(oTgt)
    ' Ne degisti
    Dim lead As String, nK As Long
    If OtoEN() Then
        lead = "=""" & Replace(nm, """", "") & " in ""&" & OzFD("$C$5", g) & "&"": ""&" & OzFN("$AB$5") & "&"". """
    Else
        lead = "=" & OzFD("$C$5", g) & TX("&"" i\u00E7in ") & Replace(nm, """", "") & ": ""&" & OzFN("$AB$5") & "&"". """
    End If
    If pIdx > 0 Then lead = lead & "&IF(N($AB$6)=0,"""",""" & T2(cmpWord & LX(TX(" g\u00F6re de\u011Fi\u015Fim ")), "Change vs " & cmpWord & ": ") & """&" & OzFP("$AB$5/$AB$6-1", True) & "&"". "")"
    If oTgt > 0 Then lead = lead & "&IF(N($AB$7)=0,"""",""" & Replace(nm & " / " & mPNames(oTgt), """", "") & T2(" ", ": ") & """&" & OzFP("$AB$5/$AB$7", False) & "&"". "")"
    If manX Then lead = lead & "&IF(N($AB$7)=0,"""",""" & T2(LX("Hedef "), "Target ") & """&" & OzFN("$AB$7") & "&""" & T2(TX("; ula\u015F\u0131lan "), "; reached ") & """&" & OzFP("$AB$5/$AB$7", False) & "&IF($AB$5<$AB$7,""" & T2(", kalan ", ", ") & """&" & OzFN("($AB$7-$AB$5)") & "&""" & T2(". ", " to go. ") & """,""" & T2(TX(", hedef a\u015F\u0131ld\u0131. "), ", target exceeded. ") & """))"
    For k = 1 To oNR
        j = 15 + (k - 1) * 4
        If oRPct(k) Then
            lead = lead & "&IF(N(" & OA(j + 1, 28) & ")=0,"""",""" & oRLab(k) & T2(" ", ": ") & """&" & IIf(OtoEN(), "FIXED(" & OA(j, 29) & "*100,2)&""%""", """%""&FIXED(" & OA(j, 29) & "*100,2)") & "&"". "")"
        Else
            lead = lead & "&IF(N(" & OA(j + 1, 28) & ")=0,"""",""" & oRLab(k) & T2(" ", ": ") & """&" & OzFN(OA(j, 29)) & "&"". "")"
        End If
    Next k
    If oND > 0 And pIdx > 0 Then
        nK = OzChangeTable(dv, ps(e), ps(pIdx), g, curC, prevC, mRef, tRef, e, ps)
        If nK > 0 Then
            lead = lead & "&""" & IIf(oAgg = "sum", T2(LX(TX("De\u011Fi\u015Fimin en b\u00FCy\u00FCk kayna\u011F\u0131 ")), "Biggest source of change: "), T2(LX(TX("En \u00E7ok de\u011Fi\u015Fen ")), "Changed most: ")) & """&INDEX($K$58:$K$" & 57 + nK & ",MATCH(MAX($L$58:$L$" & 57 + nK & "),$L$58:$L$" & 57 + nK & ",0))&"" (""&" & OzFSN("INDEX($F$58:$F$" & 57 + nK & ",MATCH(MAX($L$58:$L$" & 57 + nK & "),$L$58:$L$" & 57 + nK & ",0))") & "&"")."""
        End If
    End If
    mOS.Range("B3").Formula = lead
    ' Kirilimlar
    mBrkDv = dv
    mBrkLo = ps(e)
    mBrkHi = OzPNext(ps(e), g)
    For k = 1 To IIf(oND > 2, 2, oND)
        OzBreak k, oDims(k), mRef, oAgg, curB & OzFS(oDims(k)), IIf(pIdx > 0, prevB & OzFS(oDims(k)), ""), 37, 2 + (k - 1) * 7, 52, 9 + (k - 1) * 7, 17 + (k - 1) * 5
    Next k
    mBrkLo = 0
    mBrkHi = 0
End Sub


' Ucuncu kirilimda etkisi buyuk (toplamin %5'i) en cok dort degisim
Private Sub OzMore(ByRef dv As Variant, ByRef mv As Variant, ByVal d3 As Long, ByVal pCur As Double, ByVal pPrev As Double, ByVal g As String, ByVal tot As Double, ByVal cw As String, ByRef aT() As String, ByRef aW() As Double, ByRef nA As Long)
    Dim v As Variant, keys As Object, nm() As String, a() As Double, nK As Long, i As Long, k As Long, j As Long, x As Double, y As Double, p As Double, t As Long, b As Long, q As Double
    v = OzCol(d3)
    Set keys = NewSet()
    ReDim a(1 To 4, 1 To 1)
    For i = 1 To oRows
        If oSkip(i) Then
        ElseIf OzNum(dv(i), x) Then
            p = OzPStart(x, g)
            If (p = pCur Or p = pPrev) And Len(OzKey(v(i))) > 0 Then
                k = IndexGet(keys, OzKey(v(i)))
                If k = 0 Then
                    nK = nK + 1
                    k = nK
                    IndexPut keys, OzKey(v(i)), k
                    ReDim Preserve nm(1 To nK)
                    ReDim Preserve a(1 To 4, 1 To nK)
                    nm(k) = OzKey(v(i))
                End If
                y = 1
                If oMain > 0 Then
                    If Not OzNum(mv(i), y) Then y = 0
                End If
                j = IIf(p = pCur, 1, 2)
                a(j, k) = a(j, k) + y
                a(j + 2, k) = a(j + 2, k) + 1
            End If
        End If
    Next i
    If oAgg = "mean" Then
        For k = 1 To nK
            If a(3, k) > 0 Then a(1, k) = a(1, k) / a(3, k)
            If a(4, k) > 0 Then a(2, k) = a(2, k) / a(4, k)
        Next k
    End If
    For t = 1 To 4
        b = 0
        For k = 1 To nK
            If a(2, k) <> 0 And a(3, k) >= 0 Then
                If b = 0 Then
                    b = k
                ElseIf Abs(a(1, k) - a(2, k)) > Abs(a(1, b) - a(2, b)) Then
                    b = k
                End If
            End If
        Next k
        If b = 0 Then Exit For
        q = a(1, b) - a(2, b)
        x = a(1, b) / a(2, b) - 1
        If Abs(q) < Abs(tot) * 0.05 Then Exit For
        If (x < -0.15 Or x > 0.2) And nA < 390 Then
            nA = nA + 1
            aT(nA) = nm(b) & " (" & mPNames(d3) & "): " & IIf(x < 0, T2(LX(TX("Belirgin d\u00FC\u015F\u00FC\u015F")), "Marked fall"), T2(LX(TX("Belirgin art\u0131\u015F")), "Marked rise")) & ". " & cw & IIf(q >= 0, "+", TX("\u2212")) & OzTxtC(Abs(q)) & " (" & OzTxtPct1(x) & ")"
            aW(nA) = 1 + IIf(Abs(q) / Abs(tot) > 0.9, 0.9, Abs(q) / Abs(tot))
        End If
        a(3, b) = -1
    Next t
End Sub


' Kiyas sozu (uyari metninde)
Private Function OzCmpWord(ByVal g As String, ByVal pCur As Double, ByVal pPrev As Double) As String
    If (g = "month" Or g = "quarter") And pPrev = CDbl(DateSerial(Year(CDate(pCur)) - 1, Month(CDate(pCur)), 1)) Then
        OzCmpWord = T2(LX(TX("Ge\u00E7en y\u0131l\u0131n ayn\u0131 d\u00F6nemine g\u00F6re ")), "vs the same period last year ")
    ElseIf g = "year" Then
        OzCmpWord = T2(TX("\u00D6nceki y\u0131la g\u00F6re "), "vs the previous year ")
    ElseIf g = "quarter" Then
        OzCmpWord = T2(TX("\u00D6nceki \u00E7eyre\u011Fe g\u00F6re "), "vs the previous quarter ")
    ElseIf g = "month" Then
        OzCmpWord = T2(LX(TX("\u00D6nceki aya g\u00F6re ")), "vs the previous month ")
    ElseIf g = "week" Then
        OzCmpWord = T2(TX("\u00D6nceki haftaya g\u00F6re "), "vs the previous week ")
    Else
        OzCmpWord = T2(TX("\u00D6nceki g\u00FCne g\u00F6re "), "vs the previous day ")
    End If
End Function

' Kisa sayi: 141,3 bin / 27 bin / 9.371 (tarayiciyla ayni yazim)
Private Function OzTxtC(ByVal x As Double) As String
    Dim s As String, u As String
    If Abs(x) >= 1000000# Then
        s = Format$(x / 1000000#, "#,##0.0")
        u = T2(LX(" Mn"), "M")
    ElseIf Abs(x) >= 10000# Then
        s = Format$(x / 1000#, "0.0")
        u = T2(" bin", "K")
    ElseIf Abs(x) >= 100 Then
        OzTxtC = Format$(x, "#,##0")
        Exit Function
    Else
        s = Format$(x, "0.00")
        If Right$(s, 1) = "0" Then s = Left$(s, Len(s) - 1)
    End If
    If Right$(s, 1) = "0" Then s = Left$(s, Len(s) - 2)
    OzTxtC = s & u
End Function

Private Function OzTxtPct1(ByVal x As Double) As String
    Dim s As String
    s = Format$(Abs(x) * 100, "#,##0.0")
    If Right$(s, 1) = "0" Then s = Left$(s, Len(s) - 2)
    OzTxtPct1 = IIf(x >= 0, "+", TX("\u2212")) & T2("%" & s, s & "%")
End Function


' Grubun kendi gecmisine gore dikkat ceken durumu: kaydi kesilen, ust uste dusen/artan, son donemlerin en dusugu/yuksegi.
' Onemsiz gruplar (toplamin %3'unden az) yazilmaz; her grup icin yalniz en onemli durum.
Private Sub OzWatch(ByRef dv As Variant, ByRef v1 As Variant, ByRef v2 As Variant, ByRef mv As Variant, ByVal d1 As Long, ByVal d2 As Long, ByVal g As String, ByVal e As Long, ByRef ps() As Double, ByRef aT() As String, ByRef aW() As Double, ByRef nA As Long, ByRef told As String)
    Dim n As Long, f As Long, i As Long, j As Long, k As Long, x As Double, y As Double, p As Double, key As String, keys As Object, nK As Long, nm() As String, a() As Double
    Dim tot As Double, totP As Double, bs As Double, avg As Double, cur As Double, share As Double, lo As Double, hi As Double, w As Double, t As String, u As String, uG As String
    n = IIf(e < 12, e, 12)
    If n < 6 Then Exit Sub
    f = e - n
    Set keys = NewSet()
    ReDim a(1 To 12, 1 To 1)
    ReDim nm(1 To 1)
    For i = 1 To oRows
        If oSkip(i) Then
        ElseIf OzNum(dv(i), x) Then
            p = OzPStart(x, g)
            j = 0
            For k = 1 To n
                If ps(f + k) = p Then j = k
            Next k
            If j > 0 And Len(OzKey(v1(i))) > 0 Then
                key = OzKey(v1(i))
                If d2 > 0 Then
                    If Len(OzKey(v2(i))) = 0 Then key = "" Else key = key & TX(" \u00B7 ") & OzKey(v2(i))
                End If
                If Len(key) > 0 Then
                    k = IndexGet(keys, key)
                    If k = 0 Then
                        nK = nK + 1
                        IndexPut keys, key, nK
                        k = nK
                        ReDim Preserve a(1 To 12, 1 To nK)
                        ReDim Preserve nm(1 To nK)
                        nm(nK) = key
                    End If
                    y = 1
                    If oMain > 0 Then
                        If Not OzNum(mv(i), y) Then y = 0
                    End If
                    a(j, k) = a(j, k) + y
                End If
            End If
        End If
    Next i
    For k = 1 To nK
        tot = tot + a(n, k)
        For j = 1 To n - 1
            totP = totP + a(j, k)
        Next j
    Next k
    bs = IIf(tot > totP / (n - 1), tot, totP / (n - 1))
    If bs <= 0 Then Exit Sub
    Select Case g
        Case "week"
            u = T2(TX("haftad\u0131r"), "weeks")
            uG = T2(TX("haftan\u0131n"), "weeks")
        Case "month"
            u = T2(TX("ayd\u0131r"), "months")
            uG = T2(TX("ay\u0131n"), "months")
        Case "quarter"
            u = T2(TX("\u00E7eyrektir"), "quarters")
            uG = T2(TX("\u00E7eyre\u011Fin"), "quarters")
        Case "year"
            u = T2(TX("y\u0131ld\u0131r"), "years")
            uG = T2(TX("y\u0131l\u0131n"), "years")
        Case Else
            u = T2(TX("g\u00FCnd\u00FCr"), "days")
            uG = T2(TX("g\u00FCn\u00FCn"), "days")
    End Select
    For k = 1 To nK
        cur = a(n, k)
        avg = 0
        lo = 1E+300
        hi = -1E+300
        For j = 1 To n - 1
            avg = avg + a(j, k)
            If a(j, k) < lo Then lo = a(j, k)
            If a(j, k) > hi Then hi = a(j, k)
        Next j
        avg = avg / (n - 1)
        share = IIf(cur > avg, cur, avg) / bs
        t = ""
        If share >= 0.03 Then
            If cur = 0 And avg > 0 And a(n - 1, k) > 0 And a(n - 2, k) > 0 And a(n - 3, k) > 0 Then
                t = T2(TX("Bu d\u00F6nem hi\u00E7 kay\u0131t yok. \u00D6nceki d\u00F6nemlerin ortalamas\u0131 "), "No records this period. Average of earlier periods ") & OzTxtC(avg)
                w = 4
            ElseIf OzRun(a, k, n, -1) Then
                If cur / a(n - 3, k) <= 0.85 Then
                    t = T2("3 " & u & TX(" d\u00FC\u015F\u00FCyor. "), "Falling for 3 " & u & ". ") & OzTxtC(a(n - 3, k)) & " " & ChrW$(8594) & " " & OzTxtC(cur) & " (" & OzTxtPct1(cur / a(n - 3, k) - 1) & ")"
                    w = 3
                End If
            End If
            If Len(t) = 0 And cur > 0 And cur <= 0.8 * avg And cur <= lo Then
                t = T2("Son " & n & " " & uG & TX(" en d\u00FC\u015F\u00FC\u011F\u00FC. Ortalama "), "Lowest in " & n & " " & uG & ". Average ") & OzTxtC(avg) & T2(TX(", \u015Fimdi "), ", now ") & OzTxtC(cur)
                w = 2.5
            End If
            If Len(t) = 0 Then
                If OzRun(a, k, n, 1) Then
                    If cur / a(n - 3, k) >= 1.2 Then
                        t = T2("3 " & u & TX(" art\u0131yor. "), "Rising for 3 " & u & ". ") & OzTxtC(a(n - 3, k)) & " " & ChrW$(8594) & " " & OzTxtC(cur) & " (" & OzTxtPct1(cur / a(n - 3, k) - 1) & ")"
                        w = 2
                    End If
                End If
            End If
            If Len(t) = 0 And avg > 0 And cur >= 1.25 * avg And cur >= hi Then
                t = T2("Son " & n & " " & uG & TX(" en y\u00FCkse\u011Fi. Ortalama "), "Highest in " & n & " " & uG & ". Average ") & OzTxtC(avg) & T2(TX(", \u015Fimdi "), ", now ") & OzTxtC(cur)
                w = 2
            End If
        End If
        If Len(t) > 0 And nA < 200 Then
            nA = nA + 1
            aT(nA) = nm(k) & ": " & t
            aW(nA) = w + IIf(share > 0.45, 0.45, share)
            told = told & vbLf & nm(k) & vbLf
        End If
    Next k
End Sub

' Son uc adim ayni yonde mi (dr = 1 artis, -1 dusus)
Private Function OzRun(ByRef a() As Double, ByVal k As Long, ByVal n As Long, ByVal dr As Long) As Boolean
    If a(n - 3, k) <= 0 Then Exit Function
    OzRun = ((a(n, k) - a(n - 1, k)) * dr > 0 And (a(n - 1, k) - a(n - 2, k)) * dr > 0 And (a(n - 2, k) - a(n - 3, k)) * dr > 0)
End Function


' Kirilim ciftlerinde bu donem ve kiyas; |fark|a gore sirali yazilir, en buyuk 7'si grafige
Private Function OzChangeTable(ByRef dv As Variant, ByVal pCur As Double, ByVal pPrev As Double, ByVal g As String, ByVal curC As String, ByVal prevC As String, ByVal mRef As String, ByVal tRef As String, ByVal e As Long, ByRef ps() As Double) As Long
    Dim d1 As Long, d2 As Long, v1 As Variant, v2 As Variant, mv As Variant, tv As Variant, keys As Object, kName() As String, k1() As String, k2() As String, nowV() As Double, prevV() As Double, nowN() As Long, prevN() As Long, t3() As Double, a3() As Double
    Dim i As Long, n As Long, key As String, idx As Long, x As Double, p As Double, y As Double, ord() As Long, j As Long, tmp As Long, r As Long, r0 As Long, last3 As Double, rr As Long, nShow As Long, crit As String, c As Long, q As Double, k As Long
    ' HTML'deki gibi: 30'dan az farkli degerli kirilimlar; ikisinin carpimi 60'i gecmezse birlikte
    For i = 1 To oND
        If mPUniq(oDims(i)) <= 30 Then
            If d1 = 0 Then
                d1 = oDims(i)
            ElseIf d2 = 0 Then
                If mPUniq(d1) * mPUniq(oDims(i)) <= 60 Then d2 = oDims(i)
                Exit For
            End If
        End If
    Next i
    If d1 = 0 Then Exit Function
    v1 = OzCol(d1)
    If d2 > 0 Then v2 = OzCol(d2)
    If oMain > 0 Then mv = OzCol(oMain)
    If oTgt > 0 Then tv = OzCol(oTgt)
    If e >= 3 Then last3 = ps(e - 2) Else last3 = ps(1)
    Set keys = NewSet()
    ReDim kName(1 To 1)
    For i = 1 To oRows
        If oSkip(i) Then
        ElseIf OzNum(dv(i), x) Then
            p = OzPStart(x, g)
            If p = pCur Or p = pPrev Or (p >= last3 And p <= pCur) Then
                key = OzKey(v1(i))
                If d2 > 0 Then key = key & TX(" \u00B7 ") & OzKey(v2(i))
                ' Eksik ikinci kirilim degeri birlesime girmez (tarayicidaki gibi)
                If Len(OzKey(v1(i))) > 0 And (d2 = 0 Or Len(OzKey(v2(i))) > 0) Then
                    idx = IndexGet(keys, key)
                    If idx = 0 Then
                        n = n + 1
                        IndexPut keys, key, n
                        idx = n
                        ReDim Preserve kName(1 To n)
                        ReDim Preserve k1(1 To n)
                        ReDim Preserve k2(1 To n)
                        ReDim Preserve nowV(1 To n)
                        ReDim Preserve prevV(1 To n)
                        ReDim Preserve nowN(1 To n)
                        ReDim Preserve prevN(1 To n)
                        ReDim Preserve t3(1 To n)
                        ReDim Preserve a3(1 To n)
                        kName(n) = key
                        k1(n) = OzKey(v1(i))
                        If d2 > 0 Then k2(n) = OzKey(v2(i))
                    End If
                    y = 1
                    If oMain > 0 Then
                        If Not OzNum(mv(i), y) Then y = 0
                    End If
                    If p = pCur Then
                        nowV(idx) = nowV(idx) + y
                        nowN(idx) = nowN(idx) + 1
                    End If
                    If p = pPrev Then
                        prevV(idx) = prevV(idx) + y
                        prevN(idx) = prevN(idx) + 1
                    End If
                    If oTgt > 0 And p >= last3 And p <= pCur Then
                        a3(idx) = a3(idx) + y
                        If OzNum(tv(i), q) Then t3(idx) = t3(idx) + q
                    End If
                End If
            End If
        End If
    Next i
    If n = 0 Then Exit Function
    If oAgg = "mean" Then
        For i = 1 To n
            If nowN(i) > 0 Then nowV(i) = nowV(i) / nowN(i)
            If prevN(i) > 0 Then prevV(i) = prevV(i) / prevN(i)
        Next i
    End If
    ReDim ord(1 To n)
    For i = 1 To n
        ord(i) = i
    Next i
    For i = 1 To n - 1
        For j = i + 1 To n
            If Abs(nowV(ord(j)) - prevV(ord(j))) > Abs(nowV(ord(i)) - prevV(ord(i))) Then
                tmp = ord(i)
                ord(i) = ord(j)
                ord(j) = tmp
            End If
        Next j
    Next i
    If n > 40 Then n = 40
    ' Uyarilar: "Ne degisti" grafiginin soylemedigini soyler (tarayicidaki ozWatch ile ayni kural ve metin)
    Dim aT() As String, aW() As Double, nA As Long, tot As Double, told As String, cw As String, d3 As Long, nB As Long
    ReDim aT(1 To 400)
    ReDim aW(1 To 400)
    If oAgg = "sum" Then OzWatch dv, v1, v2, mv, d1, d2, g, e, ps, aT, aW, nA, told
    For i = 1 To UBound(nowV)
        tot = tot + nowV(i)
    Next i
    If tot = 0 Then tot = 1
    cw = OzCmpWord(g, pCur, pPrev)
    ' Grafikte olmayan bir kirilim varsa (or. urun) buyuk degisimler oradan yazilir; yoksa grafikteki gruplar tekrarlanir
    For i = 1 To oND
        If d3 = 0 And oDims(i) <> d1 And oDims(i) <> d2 Then d3 = oDims(i)
    Next i
    nB = nA
    If d3 > 0 Then OzMore dv, mv, d3, pCur, pPrev, g, tot, cw, aT, aW, nA
    For i = 1 To IIf(nA > nB, 0, n)
        j = ord(i)
        If prevV(j) <> 0 And InStr(told, vbLf & kName(j) & vbLf) = 0 And nA < 390 Then
            x = nowV(j) / prevV(j) - 1
            q = nowV(j) - prevV(j)
            If Abs(q) >= Abs(tot) * 0.03 And (x < -0.15 Or x > 0.2) Then
                nA = nA + 1
                aT(nA) = kName(j) & ": " & IIf(x < 0, T2(LX(TX("Belirgin d\u00FC\u015F\u00FC\u015F")), "Marked fall"), T2(LX(TX("Belirgin art\u0131\u015F")), "Marked rise")) & ". " & cw & IIf(q >= 0, "+", TX("\u2212")) & OzTxtC(Abs(q)) & " (" & OzTxtPct1(x) & ")"
                aW(nA) = 1 + IIf(Abs(q) / Abs(tot) > 0.9, 0.9, Abs(q) / Abs(tot))
            End If
        End If
    Next i
    If oTgt > 0 Then
        For i = 1 To n
            j = ord(i)
            If t3(j) > 0 Then
                x = a3(j) / t3(j)
                If (x < 0.9 Or x > 1.1) And nA < 390 Then
                    nA = nA + 1
                    aT(nA) = kName(j) & ": " & T2(TX("Son \u00FC\u00E7 d\u00F6nemde ") & mPNames(oTgt) & " ile arada fark. ", "Gap to " & mPNames(oTgt) & " over the last three periods. ") & mPNames(oMain) & " / " & mPNames(oTgt) & ": " & Mid$(OzTxtPct1(x), 2)
                    aW(nA) = 3 + IIf(Abs(1 - x) > 0.9, 0.9, Abs(1 - x))
                End If
            End If
        Next i
    End If
    For k = 1 To 5
        j = 0
        For i = 1 To nA
            If aW(i) > 0 Then
                If j = 0 Then
                    j = i
                ElseIf aW(i) > aW(j) + 0.000000001 Then
                    j = i
                End If
            End If
        Next i
        If j > 0 Then
            OzAlert aT(j), "uyari"
            aW(j) = 0
        End If
    Next k
    ' Tablo: B..L, satir 58'den
    r0 = 57
    mOS.Cells(r0 - 1, 2).Value = LX(TX("'Ne de\u011Fi\u015Fti? Bu d\u00F6nem ile k\u0131yas d\u00F6nemi aras\u0131ndaki fark"))
    mOS.Cells(r0 - 1, 2).Font.Bold = True
    mOS.Cells(r0, 2).Value = "'" & mPNames(d1)
    If d2 > 0 Then mOS.Cells(r0, 3).Value = "'" & mPNames(d2)
    mOS.Cells(r0, 4).Value = LX(TX("'Bu d\u00F6nem"))
    mOS.Cells(r0, 5).Value = LX(TX("'K\u0131yas"))
    mOS.Cells(r0, 6).Value = LX("'Fark")
    mOS.Cells(r0, 7).Value = LX(TX("'De\u011Fi\u015Fim"))
    If oTgt > 0 Then
        mOS.Cells(r0, 8).Value = "'" & mPNames(oTgt)
        mOS.Cells(r0, 9).Value = LX("'Oran")
    End If
    mOS.Cells(r0, 11).Value = LX("'Etiket")
    mOS.Cells(r0, 12).Value = T2("'|Fark|", "'|Difference|")
    mOS.Range(mOS.Cells(r0, 2), mOS.Cells(r0, 12)).Font.Bold = True
    For i = 1 To n
        j = ord(i)
        rr = r0 + i
        mOS.Cells(rr, 2).Value = "'" & k1(j)
        crit = CatCrit(OzSrc(d1), OA(rr, 2))
        If d2 > 0 Then
            mOS.Cells(rr, 3).Value = "'" & k2(j)
            crit = crit & "," & CatCrit(OzSrc(d2), OA(rr, 3))
        End If
        mOS.Cells(rr, 4).Formula = "=" & ValF(mRef, oAgg, curC & "," & crit)
        mOS.Cells(rr, 5).Formula = "=" & ValF(mRef, oAgg, prevC & "," & crit)
        mOS.Cells(rr, 6).Formula = "=" & OA(rr, 4) & "-" & OA(rr, 5)
        mOS.Cells(rr, 7).Formula = "=IF(N(" & OA(rr, 5) & ")=0,""""," & OA(rr, 4) & "/" & OA(rr, 5) & "-1)"
        If oTgt > 0 Then
            mOS.Cells(rr, 8).Formula = "=SUMIFS(" & tRef & "," & curC & "," & crit & ")"
            mOS.Cells(rr, 9).Formula = "=IF(N(" & OA(rr, 8) & ")=0,""""," & OA(rr, 4) & "/" & OA(rr, 8) & ")"
        End If
        If d2 > 0 Then
            mOS.Cells(rr, 11).Formula = "=" & OA(rr, 2) & TX("&"" \u00B7 ""&") & OA(rr, 3)
        Else
            mOS.Cells(rr, 11).Formula = "=" & OA(rr, 2)
        End If
        mOS.Cells(rr, 12).Formula = "=ABS(" & OA(rr, 6) & ")"
    Next i
    mOS.Range(mOS.Cells(r0 + 1, 4), mOS.Cells(r0 + n, 6)).NumberFormat = "#,##0"
    mOS.Range(mOS.Cells(r0 + 1, 8), mOS.Cells(r0 + n, 8)).NumberFormat = "#,##0"
    mOS.Range(mOS.Cells(r0 + 1, 7), mOS.Cells(r0 + n, 7)).NumberFormat = "+0.0%;-0.0%;0.0%"
    mOS.Range(mOS.Cells(r0 + 1, 9), mOS.Cells(r0 + n, 9)).NumberFormat = "0.0%"
    mOS.Range(mOS.Cells(r0, 11), mOS.Cells(r0 + n, 12)).Font.Color = RGB(150, 150, 150)
    nShow = n
    If nShow > 7 Then nShow = 7
    OzDivergeColors OzChart(57, 20, 10, 36, 17, LX(TX("Ne de\u011Fi\u015Fti? (k\u0131yas d\u00F6nemine g\u00F6re fark)")), mOS.Range(mOS.Cells(r0 + 1, 11), mOS.Cells(r0 + nShow, 11)), mOS.Range(mOS.Cells(r0 + 1, 6), mOS.Cells(r0 + nShow, 6)), Nothing, ""), oLow
    OzChangeTable = n
End Function


' Bir kirilimin tablosu ve cubuk grafigi; anahtarlar bu donemin buyuklugune gore ilk 8
Private Sub OzBreak(ByVal k As Long, ByVal dc As Long, ByVal mRef As String, ByVal agg As String, ByVal curC As String, ByVal prevC As String, ByVal ch1 As Long, ByVal cc1 As Long, ByVal ch2 As Long, ByVal cc2 As Long, ByVal tc As Long)
    Dim v As Variant, mv As Variant, keys As Object, kName() As String, tot() As Double, cnt() As Long, i As Long, n As Long, idx As Long, key As String, y As Double, ord() As Long, j As Long, tmp As Long, r0 As Long, rr As Long, nShow As Long
    Dim ct() As Double, cc() As Long, inP As Boolean, dx As Double, ttl As String
    v = OzCol(dc)
    If oMain > 0 Then mv = OzCol(oMain)
    Set keys = NewSet()
    ReDim kName(1 To 1)
    For i = 1 To oRows
        key = OzKey(v(i))
        If oSkip(i) Then key = ""
        If Len(key) > 0 Then
            idx = IndexGet(keys, key)
            If idx = 0 Then
                n = n + 1
                IndexPut keys, key, n
                idx = n
                ReDim Preserve kName(1 To n)
                ReDim Preserve tot(1 To n)
                ReDim Preserve cnt(1 To n)
                ReDim Preserve ct(1 To n)
                ReDim Preserve cc(1 To n)
                kName(n) = key
            End If
            y = 1
            If oMain > 0 Then
                If Not OzNum(mv(i), y) Then y = 0
            End If
            tot(idx) = tot(idx) + y
            cnt(idx) = cnt(idx) + 1
            inP = False
            If mBrkHi > mBrkLo Then
                If OzNum(mBrkDv(i), dx) Then inP = (dx >= mBrkLo And dx < mBrkHi)
            End If
            If inP Then
                ct(idx) = ct(idx) + y
                cc(idx) = cc(idx) + 1
            End If
        End If
    Next i
    If n = 0 Then Exit Sub
    ReDim ord(1 To n)
    For i = 1 To n
        ord(i) = i
        If agg = "mean" And cnt(i) > 0 Then tot(i) = tot(i) / cnt(i)
        If agg = "mean" And cc(i) > 0 Then ct(i) = ct(i) / cc(i)
    Next i
    ' Sira: bu donemin degeri (grafikte gorunen), esitse tum kayitlar
    For i = 1 To n - 1
        For j = i + 1 To n
            If ct(ord(j)) > ct(ord(i)) Or (ct(ord(j)) = ct(ord(i)) And tot(ord(j)) > tot(ord(i))) Then
                tmp = ord(i)
                ord(i) = ord(j)
                ord(j) = tmp
            End If
        Next j
    Next i
    If n > 8 Then n = 8
    r0 = 57
    mOS.Cells(r0 - 1, tc).Value = "'" & mPNames(dc)
    mOS.Cells(r0 - 1, tc).Font.Bold = True
    mOS.Cells(r0, tc).Value = "'" & mPNames(dc)
    mOS.Cells(r0, tc + 1).Value = LX(TX("'De\u011Fer"))
    If Len(prevC) > 0 Then
        mOS.Cells(r0, tc + 2).Value = LX(TX("'K\u0131yas"))
        mOS.Cells(r0, tc + 3).Value = LX(TX("'De\u011Fi\u015Fim"))
    End If
    mOS.Range(mOS.Cells(r0, tc), mOS.Cells(r0, tc + 3)).Font.Bold = True
    For i = 1 To n
        rr = r0 + i
        mOS.Cells(rr, tc).Value = "'" & kName(ord(i))
        mOS.Cells(rr, tc + 1).Formula = "=" & OzBreakVal(mRef, agg, curC, CatCrit(OzSrc(dc), OA(rr, tc)))
        mOS.Cells(rr, tc + 1).NumberFormat = OzNF(oMain, agg)
        If Len(prevC) > 0 Then
            mOS.Cells(rr, tc + 2).Formula = "=" & OzBreakVal(mRef, agg, prevC, CatCrit(OzSrc(dc), OA(rr, tc)))
            mOS.Cells(rr, tc + 2).NumberFormat = OzNF(oMain, agg)
            mOS.Cells(rr, tc + 3).Formula = "=IF(N(" & OA(rr, tc + 2) & ")=0,""""," & OA(rr, tc + 1) & "/" & OA(rr, tc + 2) & "-1)"
            mOS.Cells(rr, tc + 3).NumberFormat = "+0.0%;-0.0%;0.0%"
        End If
    Next i
    If oMain = 0 Then
        ttl = T2(mPNames(dc) & TX(" baz\u0131nda kay\u0131t say\u0131s\u0131"), "Records by " & mPNames(dc))
    ElseIf agg = "mean" Then
        ttl = T2(mPNames(dc) & TX(" baz\u0131nda ortalama ") & mPNames(oMain), "Average " & mPNames(oMain) & " by " & mPNames(dc))
    Else
        ttl = T2(mPNames(dc) & TX(" baz\u0131nda ") & mPNames(oMain), mPNames(oMain) & " by " & mPNames(dc))
    End If
    OzChart 57, ch1, cc1, ch2, cc2, ttl, mOS.Range(mOS.Cells(r0 + 1, tc), mOS.Cells(r0 + n, tc)), mOS.Range(mOS.Cells(r0 + 1, tc + 1), mOS.Cells(r0 + n, tc + 1)), Nothing, ""
End Sub


Private Function OzBreakVal(ByVal mRef As String, ByVal agg As String, ByVal baseC As String, ByVal crit As String) As String
    If Left$(baseC, 1) = "," Then baseC = Mid$(baseC, 2)
    If Len(baseC) > 0 Then
        OzBreakVal = ValF(mRef, agg, baseC & "," & crit)
    Else
        OzBreakVal = ValF(mRef, agg, crit)
    End If
End Function


' ---------- Liste (tarihsiz) ----------
Private Function OzMinMaxF(ByVal r As String) As String
    OzMinMaxF = "=""" & T2(TX("En d\u00FC\u015F\u00FCk \u2013 en y\u00FCksek "), TX("Lowest \u2013 highest ")) & """&" & OzFN("MIN(" & r & ")") & TX("&"" \u2013 ""&") & OzFN("MAX(" & r & ")")
End Function

Private Sub OzListe()
    Dim mRef As String, nm As String, card As Long, k As Long, firstRef As String, lead As String, mv As Variant, xs() As Double, n As Long, i As Long, x As Double, q1 As Double, q3 As Double, kk As Double, lab As Variant, c As Long
    If oMain > 0 Then
        mRef = OzSrc(oMain)
        nm = mPNames(oMain)
    End If
    firstRef = OzSrc(1)
    mOS.Range("AA5").Value = LX(TX("'Kay\u0131t"))
    OzFilters
    If Len(OzFS(0)) = 0 Then
        mOS.Range("AB5").Formula = "=ROWS(" & firstRef & ")"
    Else
        mOS.Range("AB5").Formula = "=COUNTIFS(" & Mid$(OzFS(0), 2) & ")"
    End If
    card = 1
    OzCard card, T2(TX("Kay\u0131t"), "Records"), T2(LX(TX("Tablodaki sat\u0131r")), "Rows in the table"), "=$AB$5", "#,##0", ""
    OzCalc card, T2(TX("Hesap: s\u00FCzge\u00E7lerden ge\u00E7en sat\u0131r say\u0131s\u0131"), "Calc: number of rows that pass the filters")
    lead = "=FIXED($AB$5,0)&""" & T2(LX(TX(" kay\u0131t. ")), " records. ") & """"
    If oMain > 0 Then
        mOS.Range("AA6").Value = "'" & nm & T2(" toplam", " total")
        mOS.Range("AA10").Value = "'" & nm & T2(" ortalama", " average")
        If Len(OzFS(0)) = 0 Then
            mOS.Range("AB6").Formula = "=SUM(" & mRef & ")"
            mOS.Range("AB10").Formula = "=IFERROR(AVERAGE(" & mRef & "),0)"
        Else
            mOS.Range("AB6").Formula = "=SUMIFS(" & mRef & OzFS(0) & ")"
            mOS.Range("AB10").Formula = "=IFERROR(AVERAGEIFS(" & mRef & OzFS(0) & "),0)"
        End If
        card = card + 1
        If oAgg = "mean" Then
            OzCard card, nm, T2(LX("Ortalama"), "Average"), "=$AB$10", OzNF(oMain, "mean"), IIf(OzNonAdd(oMain), OzMinMaxF(mRef), "=""" & T2(LX("Toplam "), "Total ") & """&" & OzFN("$AB$6"))
        Else
            OzCard card, nm, T2(LX("Toplam"), "Total"), "=$AB$6", OzNF(oMain, "sum"), "=""" & T2(LX("Ortalama "), "Average ") & """&" & OzFN("$AB$10")
        End If
        If oAgg = "mean" Then
            OzCalc card, "=""" & T2("Hesap: ", "Calc: ") & """&FIXED($AB$5,0)&""" & T2(TX(" sat\u0131r\u0131n ") & OzQ(nm) & LX(TX(" ortalamas\u0131")), " rows, average of " & OzQ(nm)) & """"
        Else
            OzCalc card, "=""" & T2("Hesap: ", "Calc: ") & """&FIXED($AB$5,0)&""" & T2(TX(" sat\u0131r\u0131n ") & OzQ(nm) & TX(" toplam\u0131"), " rows, sum of " & OzQ(nm)) & """"
        End If
        lead = lead & "&""" & Replace(nm, """", "") & T2(TX(" ortalamas\u0131 "), " average ") & """&" & OzFN("$AB$10") & IIf(OzNonAdd(oMain), "", "&""" & T2(TX(", toplam\u0131 "), ", total ") & """&" & OzFN("$AB$6")) & "&"". """
    End If
    For k = 1 To oNX
        If card < 5 Then
            card = card + 1
            mOS.Cells(6 + k, 27).Value = "'" & mPNames(oExtra(k)) & T2(" toplam", " total")
            mOS.Cells(10 + k, 27).Value = "'" & mPNames(oExtra(k)) & T2(" ortalama", " average")
            If Len(OzFS(0)) = 0 Then
                mOS.Cells(6 + k, 28).Formula = "=SUM(" & OzSrc(oExtra(k)) & ")"
                mOS.Cells(10 + k, 28).Formula = "=IFERROR(AVERAGE(" & OzSrc(oExtra(k)) & "),0)"
            Else
                mOS.Cells(6 + k, 28).Formula = "=SUMIFS(" & OzSrc(oExtra(k)) & OzFS(0) & ")"
                mOS.Cells(10 + k, 28).Formula = "=IFERROR(AVERAGEIFS(" & OzSrc(oExtra(k)) & OzFS(0) & "),0)"
            End If
            If oXAgg(k) = "mean" Then
                OzCard card, mPNames(oExtra(k)), T2(LX("Ortalama"), "Average"), "=" & OA(10 + k, 28), OzNF(oExtra(k), "mean"), IIf(OzNonAdd(oExtra(k)), OzMinMaxF(OzSrc(oExtra(k))), "=""" & T2(LX("Toplam "), "Total ") & """&" & OzFN(OA(6 + k, 28)))
            Else
                OzCard card, mPNames(oExtra(k)), T2(LX("Toplam"), "Total"), "=" & OA(6 + k, 28), OzNF(oExtra(k), "sum"), "=""" & T2(LX("Ortalama "), "Average ") & """&" & OzFN(OA(10 + k, 28))
            End If
        End If
    Next k
    For k = 1 To IIf(oND > 2, 2, oND)
        OzBreak k, oDims(k), mRef, oAgg, OzFS(oDims(k)), "", 20 + (k - 1) * 0, 2 + (k - 1) * 8, 36, 9 + (k - 1) * 8, 2 + (k - 1) * 6
    Next k
    If oND > 0 Then
        If oAgg = "mean" Then
            lead = lead & "&""" & T2(TX("En y\u00FCksek ortalama"), "Highest average") & " (" & Replace(mPNames(oDims(1)), """", "") & "): ""&$B$58&"" (""&" & OzFN("$C$58") & "&"")."""
        ElseIf oMain > 0 Then
            mOS.Range("AA9").Value = "'" & T2(nm & LX(" toplam (") & mPNames(oDims(1)) & LX(TX(" s\u00FCzgeci hari\u00E7)")), nm & " total (excluding the " & mPNames(oDims(1)) & " filter)")
            If Len(OzFS(oDims(1))) = 0 Then
                mOS.Range("AB9").Formula = "=SUM(" & mRef & ")"
            Else
                mOS.Range("AB9").Formula = "=SUMIFS(" & mRef & OzFS(oDims(1)) & ")"
            End If
            lead = lead & "&""" & T2(TX("En b\u00FCy\u00FCk "), "Largest ") & Replace(mPNames(oDims(1)), """", "") & ": ""&$B$58&IF(N($AB$9)=0,""."","" (" & T2(TX("toplam\u0131n "), "") & """&" & OzFP("$C$58/$AB$9", False) & "&""" & T2(TX(" kadar\u0131)."), " of the total).") & """)"
        Else
            lead = lead & "&""" & T2(TX("En b\u00FCy\u00FCk "), "Largest ") & Replace(mPNames(oDims(1)), """", "") & ": ""&$B$58&"" (""&FIXED($C$58,0)&""" & T2(TX(" kay\u0131t)."), " records).") & """"
        End If
    End If
    mOS.Range("B3").Formula = lead
    ' Uc degerler
    If oMain > 0 Then
        mv = OzCol(oMain)
        ReDim xs(1 To oRows)
        For i = 1 To oRows
            If oSkip(i) Then
            ElseIf OzNum(mv(i), x) Then
                n = n + 1
                xs(n) = x
            End If
        Next i
        If n >= 8 Then
            QuickSortD xs, 1, n
            q1 = xs(Int((n - 1) * 0.25) + 1)
            q3 = xs(Int((n - 1) * 0.75) + 1)
            kk = 1.5 * (q3 - q1)
            If oItem > 0 Then lab = OzCol(oItem) Else lab = OzCol(1)
            c = 0
            For i = 1 To oRows
                If oSkip(i) Then
                ElseIf OzNum(mv(i), x) Then
                    If x < q1 - kk Or x > q3 + kk Then
                        c = c + 1
                        If c <= 4 Then OzAlert OzKey(lab(i)) & LX(TX(": u\u00E7 de\u011Fer, ")) & nm & " " & OzTxtNum(x), "uyari"
                    End If
                End If
            Next i
        End If
    End If
End Sub


' ---------- Stok raporu ----------
Private Sub OzStok()
    Dim M0 As String, vn As String, qn As String
    Dim qRef As String, pRef As String, vRef As String, minRef As String, maxRef As String, mvRef As String, xRef As String, dRef As String, M As String, VE As String, lead As String, card As Long
    Dim dv As Variant, x As Double, mx As Double, prv As Double, i As Long, ds() As Double, nD As Long, j As Long, found As Boolean, k As Long, refCell As String
    If oQty > 0 Then qRef = OzSrc(oQty)
    If oPrice > 0 Then pRef = OzSrc(oPrice)
    If oVal > 0 Then vRef = OzSrc(oVal)
    If oMin > 0 Then minRef = OzSrc(oMin)
    If oMax > 0 Then maxRef = OzSrc(oMax)
    If oMove > 0 Then mvRef = OzSrc(oMove)
    If oExp > 0 Then xRef = OzSrc(oExp)
    If Len(vRef) > 0 Then
        VE = vRef
    ElseIf Len(qRef) > 0 And Len(pRef) > 0 Then
        VE = qRef & "*" & pRef
    Else
        VE = qRef
    End If
    If oVal > 0 Then
        vn = OzNm(oVal)
    ElseIf oQty > 0 And oPrice > 0 Then
        vn = OzNm(oQty) & TX(" \u00D7 ") & OzNm(oPrice)
    Else
        vn = OzNm(oQty)
    End If
    vn = Replace(vn, """", "")
    qn = Replace(OzNm(oQty), """", "")
    M = "1"
    ' Donemli kayit: son sayim tarihi
    If oSeries Then
        dRef = OzSrc(oDate)
        dv = OzCol(oDate)
        mx = -1E+300
        prv = -1E+300
        For i = 1 To oRows
            If OzNum(dv(i), x) Then
                found = False
                For j = 1 To nD
                    If ds(j) = x Then found = True
                Next j
                If Not found Then
                    nD = nD + 1
                    ReDim Preserve ds(1 To nD)
                    ds(nD) = x
                End If
            End If
        Next i
        If nD = 0 Then
            oSeries = False
        End If
    End If
    If oSeries Then
        QuickSortD ds, 1, nD
        mOzDrill = "eq"
        mOS.Range("B5").Value = LX("'Rapor tarihi")
        mOS.Range("C5").Value = CDate(ds(nD))
        mOS.Range("F5").Value = LX(TX("'\u00D6nceki rapor tarihi"))
        If nD > 1 Then mOS.Range("G5").Value = CDate(ds(nD - 1))
        mOS.Range("C5").NumberFormat = OzDF()
        mOS.Range("G5").NumberFormat = OzDF()
        mOS.Range("C5").Interior.Color = RGB(255, 247, 214)
        mOS.Range("G5").Interior.Color = RGB(255, 247, 214)
        M = "(" & dRef & "=$C$5)"
    End If
    OzFilters
    M0 = M
    M = "(" & M0 & OzFM(0) & ")"
    ' Gun sayimi icin referans
    mOS.Range("D5").Value = LX(TX("'G\u00FCn say\u0131m\u0131 i\u00E7in tarih"))
    If oMove > 0 Then
        mOS.Range("E5").Formula = "=MAX(" & mvRef & ")"
    ElseIf oSeries Then
        mOS.Range("E5").Formula = "=$C$5"
    Else
        mOS.Range("E5").Formula = "=TODAY()"
    End If
    mOS.Range("E5").NumberFormat = OzDF()
    mOS.Range("E5").Interior.Color = RGB(255, 247, 214)
    mOS.Range("B6").Value = LX(TX("'Sar\u0131 h\u00FCcreleri de\u011Fi\u015Ftirirsen kartlar ve c\u00FCmle yeniden hesaplan\u0131r. Dikkat listesi, ABC ve kalem listesi komut yeniden \u00E7al\u0131\u015Ft\u0131r\u0131l\u0131nca g\u00FCncellenir.")) & IIf(oVal = 0 And oPrice > 0, LX(TX(" De\u011Fer = ")) & OzNm(oQty) & TX(" \u00D7 ") & OzNm(oPrice) & ".", "")
    mOS.Range("B6").Font.Color = RGB(110, 108, 104)
    Dim qPos As String
    If Len(qRef) > 0 Then qPos = "*(" & qRef & ">0)" Else qPos = ""
    If oClosed > 0 Then
        Dim cv As Variant
        For Each cv In Split(oClosedV, "|")
            qPos = qPos & "*(" & OzSrc(oClosed) & "<>""" & Replace(CStr(cv), """", """""") & """)"
        Next cv
    End If
    mOS.Range("AA5").Value = LX("'Toplam ") & vn
    mOS.Range("AB5").Formula = "=SUMPRODUCT(" & M & "*" & VE & ")"
    mOS.Range("AA6").Value = LX(TX("'Sat\u0131r (kalem)"))
    If Len(qRef) > 0 Then
        mOS.Range("AB6").Formula = "=SUMPRODUCT(" & M & "*(" & qRef & "<>""""))"
        mOS.Range("AA7").Value = "'" & qn & LX(TX(" s\u0131f\u0131r veya alt\u0131"))
        mOS.Range("AB7").Formula = "=SUMPRODUCT(" & M & "*(" & qRef & "<>"""")*(" & qRef & "<=0))"
    Else
        mOS.Range("AB6").Formula = "=SUMPRODUCT(" & M & "*(" & vRef & "<>""""))"
    End If
    If Len(minRef) > 0 And Len(qRef) > 0 Then
        mOS.Range("AA8").Value = LX(TX("'E\u015Fik alt\u0131"))
        mOS.Range("AB8").Formula = "=SUMPRODUCT(" & M & "*(" & qRef & ">0)*(" & minRef & "<>"""")*(" & qRef & "<" & minRef & "))"
        mOS.Range("AA9").Value = LX(TX("'E\u015Fik alt\u0131 toplam"))
        mOS.Range("AB9").Formula = "=SUMPRODUCT(" & M & "*(" & qRef & ">0)*(" & minRef & "<>"""")*(" & qRef & "<" & minRef & ")*" & VE & ")"
    End If
    If Len(mvRef) > 0 Then
        mOS.Range("AA10").Value = LX(TX("'180 g\u00FCnden eski toplam"))
        mOS.Range("AB10").Formula = "=SUMPRODUCT(" & M & "*(" & mvRef & "<>"""")*(($E$5-" & mvRef & ")>180)" & qPos & "*" & VE & ")"
    End If
    If Len(xRef) > 0 Then
        mOS.Range("AA11").Value = LX(TX("'\u0130leri tarih 30 g\u00FCn"))
        mOS.Range("AB11").Formula = "=SUMPRODUCT(" & M & "*(" & xRef & "<>"""")*((" & xRef & "-$E$5)<=30)" & qPos & ")"
        mOS.Range("AA12").Value = LX(TX("'\u0130leri tarih ge\u00E7mi\u015F"))
        mOS.Range("AB12").Formula = "=SUMPRODUCT(" & M & "*(" & xRef & "<>"""")*(" & xRef & "<$E$5)" & qPos & ")"
    End If
    If Len(maxRef) > 0 And Len(qRef) > 0 Then
        mOS.Range("AA13").Value = LX(TX("'\u00DCst s\u0131n\u0131r \u00FCst\u00FC"))
        mOS.Range("AB13").Formula = "=SUMPRODUCT(" & M & "*(" & maxRef & "<>"""")*(" & maxRef & ">0)*(" & qRef & ">" & maxRef & "))"
    End If
    If oSeries And nD > 1 Then
        mOS.Range("AA14").Value = LX(TX("'\u00D6nceki rapor toplam\u0131"))
        mOS.Range("AB14").Formula = "=SUMPRODUCT((" & dRef & "=$G$5)" & OzFM(0) & "*" & VE & ")"
    End If
    ' Kartlar
    card = 1
    OzCalc card, "=""" & T2("Hesap: ", "Calc: ") & """&FIXED($AB$6,0)&""" & T2(TX(" sat\u0131r\u0131n ") & OzQ(vn) & TX(" toplam\u0131"), " rows, sum of " & OzQ(vn)) & """"
    OzCard card, T2(LX("Toplam "), "Total ") & vn, IIf(oSeries, "=DAY($C$5)&""" & T2(".", "/") & """&MONTH($C$5)&""" & T2(".", "/") & """&YEAR($C$5)", T2(LX(TX("Tablodaki b\u00FCt\u00FCn kalemler")), "All items in the table")), "=$AB$5", "#,##0", IIf(oSeries And nD > 1, OzDelta("$AB$5", "$AB$14", T2(LX(TX("\u00F6nceki rapor tarihine g\u00F6re")), "vs the previous report date")), "")
    card = card + 1
    OzCalc card, T2("Hesap: " & IIf(Len(qRef) > 0, qn, vn) & TX(" dolu sat\u0131r say\u0131s\u0131"), "Calc: rows with " & IIf(Len(qRef) > 0, qn, vn) & " filled")
    OzCard card, T2(LX("Kalem"), "Items"), IIf(oItem > 0, T2(OzNm(oItem) & LX(TX(" say\u0131s\u0131")), "Count of " & OzNm(oItem)), T2(LX(TX("Sat\u0131r say\u0131s\u0131")), "Row count")), "=$AB$6", "#,##0", IIf(Len(qRef) > 0, "=""" & T2(qn & LX(TX(" s\u0131f\u0131r olan ")), qn & " at zero: ") & """&$AB$7", "")
    If Len(minRef) > 0 And Len(qRef) > 0 Then
        card = card + 1
        OzCalc card, T2("Hesap: " & qn & " > 0 ve " & qn & " < " & OzNm(oMin) & TX(" olan sat\u0131rlar"), "Calc: rows where 0 < " & qn & " < " & OzNm(oMin))
        OzCard card, OzNm(oQty) & " < " & OzNm(oMin), T2(LX(TX("Kalem say\u0131s\u0131")), "Item count"), "=$AB$8", "#,##0", "=""" & T2(LX("Toplam "), "Total ") & vn & " ""&" & OzFN("$AB$9")
    End If
    If Len(mvRef) > 0 Then
        card = card + 1
        OzCalc card, T2("Hesap: " & OzNm(oMove) & TX(", E5 tarihinden 180 g\u00FCnden eski sat\u0131rlar\u0131n ") & vn & TX(" toplam\u0131"), "Calc: sum of " & vn & " where " & OzNm(oMove) & " is over 180 days before E5")
        OzCard card, OzNm(oMove) & T2(LX(TX(" 180 g\u00FCnden eski")), " older than 180 days"), T2(LX("Toplam "), "Total ") & vn, "=$AB$10", "#,##0", "=IF(N($AB$5)=0,"""",""" & T2(LX(TX("Toplam\u0131n ")), "Share of total ") & """&" & OzFP("$AB$10/$AB$5", False) & ")"
    End If
    If Len(xRef) > 0 And card < 5 Then
        card = card + 1
        OzCalc card, T2("Hesap: " & OzNm(oExp) & TX(", E5 tarihinden en \u00E7ok 30 g\u00FCn sonra olan sat\u0131rlar"), "Calc: rows where " & OzNm(oExp) & " is at most 30 days after E5")
        OzCard card, OzNm(oExp) & T2(LX(TX(" 30 g\u00FCn i\u00E7inde")), " within 30 days"), T2(LX(TX("Kalem say\u0131s\u0131 (ge\u00E7mi\u015F dahil)")), "Item count (incl. passed)"), "=$AB$11", "#,##0", "=""" & T2(LX(TX("Ge\u00E7mi\u015F ")), "Passed ") & """&$AB$12"
    End If
    If Len(maxRef) > 0 And Len(qRef) > 0 And card < 5 Then
        card = card + 1
        OzCalc card, T2("Hesap: " & qn & " > " & OzNm(oMax) & TX(" olan sat\u0131rlar"), "Calc: rows where " & qn & " > " & OzNm(oMax))
        OzCard card, OzNm(oQty) & " > " & OzNm(oMax), T2(LX(TX("Kalem say\u0131s\u0131")), "Item count"), "=$AB$13", "#,##0", ""
    End If
    ' Cumle
    If OtoEN() Then
        lead = "=" & IIf(oSeries, """As of ""&DAY($C$5)&""/""&MONTH($C$5)&""/""&YEAR($C$5)&"", total " & vn & " """, """Total " & vn & " """) & "&" & OzFN("$AB$5") & "&"", ""&FIXED($AB$6,0)&"" items. """
        If Len(qRef) > 0 Then lead = lead & "&IF($AB$7=0,"""",FIXED($AB$7,0)&"" items have " & qn & " at or below zero. "")"
        If Len(minRef) > 0 And Len(qRef) > 0 Then lead = lead & "&IF($AB$8=0,"""",FIXED($AB$8,0)&"" items have " & qn & " below " & Replace(OzNm(oMin), """", "") & ". "")"
        If Len(mvRef) > 0 Then lead = lead & "&IF(N($AB$5)=0,"""",""For ""&" & OzFP("$AB$10/$AB$5", False) & "&"" of total " & vn & ", " & Replace(OzNm(oMove), """", "") & " is older than 180 days. "")"
        If Len(xRef) > 0 Then lead = lead & "&IF($AB$11=0,"""",FIXED($AB$11,0)&"" items have " & Replace(OzNm(oExp), """", "") & " within 30 days""&IF($AB$12>0,"", ""&FIXED($AB$12,0)&"" already passed."","".""))"
    Else
    lead = "=" & IIf(oSeries, TX("DAY($C$5)&"".""&MONTH($C$5)&"".""&YEAR($C$5)&"" itibar\u0131yla toplam ") & vn & " """, """Toplam " & vn & " """) & "&" & OzFN("$AB$5") & "&"", ""&FIXED($AB$6,0)&"" kalem. """
    If Len(qRef) > 0 Then lead = lead & "&IF($AB$7=0,"""",FIXED($AB$7,0)&"" kalemde " & qn & TX(" s\u0131f\u0131r veya alt\u0131nda. "")")
    If Len(minRef) > 0 And Len(qRef) > 0 Then lead = lead & "&IF($AB$8=0,"""",FIXED($AB$8,0)&"" kalemde " & qn & ", " & Replace(OzNm(oMin), """", "") & TX(" de\u011Ferinin alt\u0131nda. "")")
    If Len(mvRef) > 0 Then lead = lead & "&IF(N($AB$5)=0,"""",""Toplam " & vn & TX(" de\u011Ferinin ""&") & OzFP("$AB$10/$AB$5", False) & TX("&"" kadar\u0131nda ") & Replace(OzNm(oMove), """", "") & TX(" 180 g\u00FCnden eski. "")")
    If Len(xRef) > 0 Then lead = lead & "&IF($AB$11=0,"""",FIXED($AB$11,0)&"" kalemde " & Replace(OzNm(oExp), """", "") & TX(" 30 g\u00FCn i\u00E7inde""&IF($AB$12>0,"", ""&FIXED($AB$12,0)&"" kalemde ge\u00E7mi\u015F."","".""))")
    End If
    mOS.Range("B3").Formula = lead
    ' Kirilimlar
    For k = 1 To IIf(oND > 2, 2, oND)
        OzStokBreak k, oDims(k), "(" & M0 & OzFM(oDims(k)) & ")", VE, vn
    Next k
    If oSeries And nD > 1 Then OzStokTrend ds, nD, dRef, VE, vn
    OzStokItems
End Sub


Private Sub OzStokBreak(ByVal k As Long, ByVal dc As Long, ByVal M As String, ByVal VE As String, ByVal vn As String)
    Dim v As Variant, keys As Object, kName() As String, n As Long, i As Long, key As String, r0 As Long, rr As Long, tc As Long
    v = OzCol(dc)
    Set keys = NewSet()
    ReDim kName(1 To 1)
    For i = 1 To oRows
        key = OzKey(v(i))
        If oSkip(i) Then key = ""
        If Len(key) > 0 Then
            If IndexGet(keys, key) = 0 Then
                n = n + 1
                IndexPut keys, key, n
                ReDim Preserve kName(1 To n)
                kName(n) = key
            End If
        End If
    Next i
    If n = 0 Then Exit Sub
    If n > 12 Then n = 12
    tc = 2 + (k - 1) * 4
    r0 = 57
    mOS.Cells(r0 - 1, tc).Value = "'" & mPNames(dc)
    mOS.Cells(r0 - 1, tc).Font.Bold = True
    mOS.Cells(r0, tc).Value = "'" & mPNames(dc)
    mOS.Cells(r0, tc + 1).Value = LX(TX("'De\u011Fer"))
    mOS.Cells(r0, tc + 2).Value = LX("'Pay")
    mOS.Range(mOS.Cells(r0, tc), mOS.Cells(r0, tc + 2)).Font.Bold = True
    For i = 1 To n
        rr = r0 + i
        mOS.Cells(rr, tc).Value = "'" & kName(i)
        mOS.Cells(rr, tc + 1).Formula = "=SUMPRODUCT(" & M & "*(" & OzSrc(dc) & "=" & OA(rr, tc) & ")*" & VE & ")"
        mOS.Cells(rr, tc + 1).NumberFormat = "#,##0"
        mOS.Cells(rr, tc + 2).Formula = "=IF(SUM(" & OA(r0 + 1, tc + 1) & ":" & OA(r0 + n, tc + 1) & ")=0,""""," & OA(rr, tc + 1) & "/SUM(" & OA(r0 + 1, tc + 1) & ":" & OA(r0 + n, tc + 1) & "))"
        mOS.Cells(rr, tc + 2).NumberFormat = "0.0%"
    Next i
    OzChart 57, 20, 2 + (k - 1) * 8, 36, 9 + (k - 1) * 8, mPNames(dc) & LX(TX(" baz\u0131nda toplam ")) & vn, mOS.Range(mOS.Cells(r0 + 1, tc), mOS.Cells(r0 + n, tc)), mOS.Range(mOS.Cells(r0 + 1, tc + 1), mOS.Cells(r0 + n, tc + 1)), Nothing, ""
End Sub


Private Sub OzStokTrend(ByRef ds() As Double, ByVal nD As Long, ByVal dRef As String, ByVal VE As String, ByVal vn As String)
    Dim i As Long, r0 As Long, first As Long, n As Long
    r0 = 57
    first = nD - 25
    If first < 1 Then first = 1
    mOS.Cells(r0 - 1, 11).Value = LX(TX("'Tarihe g\u00F6re toplam ")) & vn
    mOS.Cells(r0 - 1, 11).Font.Bold = True
    mOS.Cells(r0, 11).Value = LX("'Tarih")
    mOS.Cells(r0, 12).Value = LX("'Toplam")
    For i = first To nD
        n = n + 1
        mOS.Cells(r0 + n, 11).Value = CDate(ds(i))
        mOS.Cells(r0 + n, 11).NumberFormat = OzDF()
        mOS.Cells(r0 + n, 12).Formula = "=SUMPRODUCT((" & dRef & "=" & OA(r0 + n, 11) & ")*" & VE & ")"
        mOS.Cells(r0 + n, 12).NumberFormat = "#,##0"
    Next i
    OzChart 4, 38, 2, 54, 9, LX(TX("Tarihe g\u00F6re toplam ")) & vn, mOS.Range(mOS.Cells(r0 + 1, 11), mOS.Cells(r0 + n, 11)), mOS.Range(mOS.Cells(r0 + 1, 12), mOS.Cells(r0 + n, 12)), Nothing, ""
End Sub


' ABC, dikkat listesi ve riskli kalemler (kuruldugu andaki veri)
Private Sub OzStokItems()
    Dim qv As Variant, pv As Variant, vv As Variant, mnv As Variant, mvv As Variant, xv As Variant, iv As Variant, dv As Variant, d1 As Variant
    Dim i As Long, q As Double, p As Double, v As Double, mn As Double, dt As Double, ref As Double, last As Double, x As Double, ok As Boolean
    Dim vls() As Double, risk() As Long, st() As String, ord() As Long, n As Long, j As Long, tmp As Long, tot As Double, cum As Double, cls() As String, cnt(1 To 3) As Long, cv(1 To 3) As Double, r0 As Long, rr As Long, c As Long, a As Long
    Dim used As String, firstSt As String, lbl As String
    If oQty > 0 Then qv = OzCol(oQty)
    If oPrice > 0 Then pv = OzCol(oPrice)
    If oVal > 0 Then vv = OzCol(oVal)
    If oMin > 0 Then mnv = OzCol(oMin)
    If oMove > 0 Then mvv = OzCol(oMove)
    If oExp > 0 Then xv = OzCol(oExp)
    If oItem > 0 Then iv = OzCol(oItem)
    If oND > 0 Then d1 = OzCol(oDims(1))
    If oSeries Then
        dv = OzCol(oDate)
        last = -1E+300
        For i = 1 To oRows
            If OzNum(dv(i), x) Then
                If x > last Then last = x
            End If
        Next i
    End If
    ' referans gun: sayfadaki E5
    On Error Resume Next
    mOS.Calculate
    ref = CDbl(mOS.Range("E5").Value)
    On Error GoTo 0
    If ref = 0 Then ref = CDbl(Date)
    Dim shut As Boolean, clv As Variant
    If oClosed > 0 Then clv = OzCol(oClosed)
    ReDim vls(1 To oRows)
    ReDim risk(1 To oRows)
    ReDim st(1 To oRows)
    ReDim ord(1 To oRows)
    ReDim cls(1 To oRows)
    For i = 1 To oRows
        ok = Not oSkip(i)
        If oSeries And ok Then
            ok = OzNum(dv(i), x)
            If ok Then ok = (x = last)
        End If
        If ok Then
            n = n + 1
            ord(n) = i
            q = 0
            If oQty > 0 Then
                If Not OzNum(qv(i), q) Then q = 0
            End If
            If oVal > 0 Then
                If Not OzNum(vv(i), v) Then v = 0
            ElseIf oPrice > 0 Then
                If OzNum(pv(i), p) Then v = q * p Else v = 0
            Else
                v = q
            End If
            vls(i) = v
            tot = tot + IIf(v > 0, v, 0)
            If oQty > 0 And q <= 0 Then
                If Not IsEmpty(qv(i)) Then
                    risk(i) = risk(i) + 4
                    st(i) = st(i) & OzNm(oQty) & LX(TX(" s\u0131f\u0131r; "))
                End If
            End If
            If oMin > 0 And oQty > 0 Then
                If OzNum(mnv(i), mn) Then
                    If q > 0 And q < mn Then
                        risk(i) = risk(i) + 3
                        st(i) = st(i) & T2(OzNm(oMin) & LX(TX(" alt\u0131nda; ")), "below " & OzNm(oMin) & "; ")
                    End If
                End If
            End If
            shut = False
            If oClosed > 0 Then shut = OzIsClosed(OzKey(clv(i)))
            If oExp > 0 And Not shut Then
                If OzNum(xv(i), dt) And (q > 0 Or oQty = 0) Then
                    If dt < ref Then
                        risk(i) = risk(i) + 3
                        st(i) = st(i) & OzNm(oExp) & LX(TX(" ge\u00E7ti; "))
                    ElseIf dt - ref <= 30 Then
                        risk(i) = risk(i) + 2
                        st(i) = st(i) & OzNm(oExp) & LX(TX(" 30 g\u00FCn i\u00E7inde; "))
                    End If
                End If
            End If
            If oMove > 0 And Not shut Then
                If OzNum(mvv(i), dt) And (q > 0 Or oQty = 0) Then
                    If ref - dt > 180 Then
                        risk(i) = risk(i) + 1
                        st(i) = st(i) & OzNm(oMove) & LX(TX(" 180 g\u00FCnden eski; "))
                    End If
                End If
            End If
        End If
    Next i
    If n = 0 Then Exit Sub
    ' Degere gore sirala (ABC)
    QuickSortIdx ord, vls, 1, n
    For j = 1 To n
        i = ord(j)
        If vls(i) > 0 And tot > 0 Then
            cum = cum + vls(i)
            If cum / tot <= 0.8 Or j = 1 Then
                cls(i) = "A"
                c = 1
            ElseIf cum / tot <= 0.95 Then
                cls(i) = "B"
                c = 2
            Else
                cls(i) = "C"
                c = 3
            End If
            cnt(c) = cnt(c) + 1
            cv(c) = cv(c) + vls(i)
        End If
    Next j
    r0 = 57
    If n >= 10 Then
        mOS.Cells(r0 - 1, 11).Value = LX(TX("'ABC s\u0131n\u0131flar\u0131 (b\u00FCy\u00FCkl\u00FC\u011Fe g\u00F6re: ilk %80 A, sonraki %15 B, kalan C)"))
        mOS.Cells(r0 - 1, 11).Font.Bold = True
        If oSeries Then
            mOS.Cells(r0 - 1, 15).Value = "'"
        End If
        mOS.Range(mOS.Cells(r0, 15), mOS.Cells(r0, 18)).Value = Array(T2(LX(TX("S\u0131n\u0131f")), "Class"), T2(LX("Kalem"), "Items"), T2(LX(TX("De\u011Fer")), "Value"), T2("Pay", "Share"))
        mOS.Range(mOS.Cells(r0, 15), mOS.Cells(r0, 18)).Font.Bold = True
        For c = 1 To 3
            mOS.Cells(r0 + c, 15).Value = Mid$("ABC", c, 1)
            mOS.Cells(r0 + c, 16).Value = cnt(c)
            mOS.Cells(r0 + c, 17).Value = cv(c)
            mOS.Cells(r0 + c, 17).NumberFormat = "#,##0"
            If tot > 0 Then mOS.Cells(r0 + c, 18).Value = cv(c) / tot
            mOS.Cells(r0 + c, 18).NumberFormat = "0.0%"
        Next c
        mOS.Cells(r0 - 1, 15).Value = LX(TX("'ABC s\u0131n\u0131flar\u0131"))
        mOS.Cells(r0 - 1, 15).Font.Bold = True
        mOS.Cells(r0 - 1, 11).Value = ""
    End If
    ' Riskli kalemler once, sonra degere gore
    For j = 1 To n - 1
        For a = j + 1 To n
            If risk(ord(a)) > risk(ord(j)) Then
                tmp = ord(j)
                ord(j) = ord(a)
                ord(a) = tmp
            End If
        Next a
    Next j
    ' Dikkat: her turden once biri
    For j = 1 To n
        i = ord(j)
        If Len(st(i)) > 0 Then
            firstSt = Split(st(i), ";")(0)
            If InStr(used, "|" & firstSt & "|") = 0 Then
                used = used & "|" & firstSt & "|"
                If oItem > 0 Then lbl = OzKey(iv(i)) Else lbl = LX(TX("Sat\u0131r ")) & i
                used = used & "#" & lbl & "#"
                OzAlert lbl & ": " & firstSt & IIf(oQty > 0, " (" & OzNm(oQty) & " " & Format$(qv(i), "#,##0") & ")", ""), "uyari"
            End If
        End If
    Next j
    For j = 1 To n
        i = ord(j)
        If Len(st(i)) > 0 And mOzAlertRow <= 18 Then
            If oItem > 0 Then lbl = OzKey(iv(i)) Else lbl = LX(TX("Sat\u0131r ")) & i
            If InStr(used, "#" & lbl & "#") = 0 Then
                used = used & "#" & lbl & "#"
                OzAlert lbl & ": " & Left$(st(i), Len(st(i)) - 2), "uyari"
            End If
        End If
    Next j
    ' Kalem listesi
    r0 = 72
    mOS.Cells(r0 - 1, 2).Value = LX(TX("'Kalem detay\u0131: i\u015Faretli kalemler \u00F6nce (ilk 30)"))
    mOS.Cells(r0 - 1, 2).Font.Bold = True
    c = 2
    mOS.Cells(r0, c).Value = "'" & IIf(oItem > 0, OzNm(oItem), LX(TX("Sat\u0131r")))
    If oND > 0 Then
        c = c + 1
        mOS.Cells(r0, c).Value = "'" & OzNm(oDims(1))
    End If
    If oQty > 0 Then
        c = c + 1
        mOS.Cells(r0, c).Value = "'" & OzNm(oQty)
    End If
    If oMin > 0 Then
        c = c + 1
        mOS.Cells(r0, c).Value = "'" & OzNm(oMin)
    End If
    c = c + 1
    mOS.Cells(r0, c).Value = LX(TX("'De\u011Fer"))
    c = c + 1
    mOS.Cells(r0, c).Value = LX(TX("'S\u0131n\u0131f"))
    c = c + 1
    mOS.Cells(r0, c).Value = LX("'Durum")
    mOS.Range(mOS.Cells(r0, 2), mOS.Cells(r0, c)).Font.Bold = True
    For j = 1 To IIf(n > 30, 30, n)
        i = ord(j)
        rr = r0 + j
        c = 2
        If oItem > 0 Then
            mOS.Cells(rr, c).Value = "'" & OzKey(iv(i))
        Else
            mOS.Cells(rr, c).Value = i
        End If
        If oND > 0 Then
            c = c + 1
            mOS.Cells(rr, c).Value = "'" & OzKey(d1(i))
        End If
        If oQty > 0 Then
            c = c + 1
            mOS.Cells(rr, c).Value = qv(i)
        End If
        If oMin > 0 Then
            c = c + 1
            mOS.Cells(rr, c).Value = mnv(i)
        End If
        c = c + 1
        mOS.Cells(rr, c).Value = vls(i)
        mOS.Cells(rr, c).NumberFormat = "#,##0"
        c = c + 1
        mOS.Cells(rr, c).Value = "'" & cls(i)
        c = c + 1
        If Len(st(i)) > 0 Then mOS.Cells(rr, c).Value = "'" & Left$(st(i), Len(st(i)) - 2)
    Next j
End Sub


' Dizini degere gore buyukten kucuge siralar
Private Sub QuickSortIdx(ByRef ord() As Long, ByRef vls() As Double, ByVal lo As Long, ByVal hi As Long)
    Dim i As Long, j As Long, p As Double, t As Long
    i = lo
    j = hi
    p = vls(ord((lo + hi) \ 2))
    Do While i <= j
        Do While vls(ord(i)) > p
            i = i + 1
        Loop
        Do While vls(ord(j)) < p
            j = j - 1
        Loop
        If i <= j Then
            t = ord(i)
            ord(i) = ord(j)
            ord(j) = t
            i = i + 1
            j = j - 1
        End If
    Loop
    If lo < j Then QuickSortIdx ord, vls, lo, j
    If i < hi Then QuickSortIdx ord, vls, i, hi
End Sub


' Bu dosya gen_tpl.py ile oz_tpl.json'dan uretilir; elle degistirme.
Private Function OzTplDefs() As Variant
    Dim d() As Variant
    ReDim d(1 To 11)
    d(1) = ""
    d(1) = d(1) & TX("satis|Sat\u0131\u015F performans\u0131|Sales performance|zaman|Sat\u0131\u015F tutar\u0131, hedef, adet; b\u00F6lge, kanal, \u00FCr\u00FCn k\u0131r\u0131l\u0131m\u0131|Sales amount, target, units; region, channel, product breakdown|main;Sat\u0131\u015F tu")
    d(1) = d(1) & TX("tar\u0131;Sales amount;measure;1;;tutar,ciro,satis,gelir,hasilat,revenue,sales,amount,turnover~date;Tarih;Date;date;1;;~plan;Hedef / plan;Target / plan;plan;0;;hedef,plan,butce,kota,tar")
    d(1) = d(1) & TX("get,budget,quota~x1;Sat\u0131lan adet;Units sold;int;0;;adet,miktar,quantity,qty,units,pcs~d1;Ana k\u0131r\u0131l\u0131m;Main breakdown;dim;0;;bolge,sehir,il,magaza,kanal,region,city,store,channel~d2;")
    d(1) = d(1) & TX("\u0130kinci k\u0131r\u0131l\u0131m;Second breakdown;dim;0;;urun,kategori,musteri,temsilci,product,category,customer|Ortalama sat\u0131\u015F (tutar / adet);Average sale (amount / units);main;x1;0")
    d(2) = ""
    d(2) = d(2) & TX("stok|Stok sa\u011Fl\u0131\u011F\u0131|Inventory health|stok|Miktar, birim de\u011Fer, e\u015Fik, son hareket, son kullanma|Quantity, unit value, threshold, last movement, expiry|qty;Stok miktar\u0131;Stock quantity;")
    d(2) = d(2) & TX("qty;1;;stok,miktar,mevcut,eldeki,adet,stock,quantity,qty,onhand~item;Kalem (kod);Item (code);item;0;;kod,sku,malzeme,urun,item,code,material~price;Birim de\u011Fer;Unit value;price;0;;f")
    d(2) = d(2) & TX("iyat,maliyet,birim,price,cost,unit~value;Stok de\u011Feri;Stock value;value;0;;deger,tutar,value,amount~thr;E\u015Fik (minimum);Threshold (minimum);thr;0;;min,kritik,emniyet,guvenlik,reorder")
    d(2) = d(2) & ",safety~move;Son hareket tarihi;Last movement date;move;0;;hareket,son,giris,cikis,movement,last~expiry;Son kullanma tarihi;Expiry date;expiry;0;;skt,kullanma,expiry,expiration,bes"
    d(2) = d(2) & TX("tbefore~snap;Say\u0131m / rapor tarihi;Count / report date;snap;0;;sayim,rapor,tarih,count,report,date~d1;Ana k\u0131r\u0131l\u0131m;Main breakdown;dim;0;;depo,kategori,lokasyon,warehouse,category,loc")
    d(2) = d(2) & TX("ation~d2;\u0130kinci k\u0131r\u0131l\u0131m;Second breakdown;dim;0;;|")
    d(3) = ""
    d(3) = d(3) & TX("depo|Depo operasyon verimlili\u011Fi|Warehouse operations|zaman|\u0130\u015Flenen miktar, hata oran\u0131, s\u00FCre, ki\u015Fi ba\u015F\u0131 verim|Processed volume, error rate, duration, output per person|main;\u0130\u015Flenen ")
    d(3) = d(3) & TX("miktar;Processed volume;int;1;;toplanan,islenen,sevk,yuklenen,miktar,adet,koli,palet,satir,picked,processed,shipped,lines,volume~date;Tarih;Date;date;1;;~err;Hatal\u0131 i\u015Flem;Errors;sm")
    d(3) = d(3) & TX("all;0;;hata,hatali,yanlis,eksik,error,mistake,defect~time;\u0130\u015Flem s\u00FCresi;Processing time;avg;0;;sure,dakika,saniye,dk,sn,time,duration,minutes,seconds~staff;Personel / adam-saat;Staf")
    d(3) = d(3) & TX("f / man-hours;int;0;;personel,kisi,calisan,adamsaat,headcount,staff,hours~d1;Ana k\u0131r\u0131l\u0131m;Main breakdown;dim;0;;vardiya,bolge,blok,alan,ekip,shift,zone,team~d2;\u0130kinci k\u0131r\u0131l\u0131m;Second")
    d(3) = d(3) & TX(" breakdown;dim;0;;|Hata oran\u0131;Error rate;err;main;1~Ki\u015Fi ba\u015F\u0131 miktar;Volume per person;main;staff;0")
    d(4) = ""
    d(4) = d(4) & TX("ik|Personel (\u0130K)|People (HR)|liste|\u00DCcret ortalamas\u0131, k\u0131dem veya ya\u015F; departman, lokasyon|Average pay, tenure or age; department, location|main;\u00DCcret;Pay;measure;1;mean;maas,ucret,b")
    d(4) = d(4) & TX("rut,net,salary,pay,wage~x1;K\u0131dem veya ya\u015F;Tenure or age;any;0;mean;kidem,yas,yil,tenure,age,years~d1;Ana k\u0131r\u0131l\u0131m;Main breakdown;dim;0;;departman,birim,bolum,department,unit~d2;\u0130kin")
    d(4) = d(4) & TX("ci k\u0131r\u0131l\u0131m;Second breakdown;dim;0;;lokasyon,unvan,cinsiyet,location,title,gender|")
    d(5) = ""
    d(5) = d(5) & TX("uretim|\u00DCretim ve kalite|Production and quality|zaman|\u00DCretim, plan, fire oran\u0131, duru\u015F s\u00FCresi; hat, vardiya|Output, plan, scrap rate, downtime; line, shift|main;\u00DCretim miktar\u0131;Output")
    d(5) = d(5) & ";int;1;;uretim,uretilen,miktar,adet,output,produced,quantity~date;Tarih;Date;date;1;;~plan;Plan;Plan;plan;0;;plan,hedef,target~scrap;Fire / hurda;Scrap / reject;small;0;;fire,hurda"
    d(5) = d(5) & TX(",red,iskarta,scrap,reject,defect~down;Duru\u015F s\u00FCresi;Downtime;any;0;;durus,ariza,downtime,stop~d1;Ana k\u0131r\u0131l\u0131m;Main breakdown;dim;0;;hat,makine,istasyon,tezgah,line,machine,station~d2")
    d(5) = d(5) & TX(";\u0130kinci k\u0131r\u0131l\u0131m;Second breakdown;dim;0;;vardiya,urun,shift,product|Fire oran\u0131;Scrap rate;scrap;main;1")
    d(6) = ""
    d(6) = d(6) & TX("satinalma|Sat\u0131n alma|Purchasing|zaman|Tutar, miktar, ortalama birim tutar, gecikme; tedarik\u00E7i|Spend, quantity, average unit cost, delay; supplier|main;Sat\u0131n alma tutar\u0131;Spend;measu")
    d(6) = d(6) & TX("re;1;;tutar,harcama,bedel,maliyet,amount,spend,cost~date;Tarih;Date;date;1;;~plan;B\u00FCt\u00E7e;Budget;plan;0;;butce,plan,hedef,budget~qty;Miktar;Quantity;int;0;;miktar,adet,quantity,qty~d")
    d(6) = d(6) & TX("elay;Gecikme (g\u00FCn);Delay (days);avg;0;;gecikme,geciken,delay,late~d1;Ana k\u0131r\u0131l\u0131m;Main breakdown;dim;0;;tedarikci,firma,satici,supplier,vendor~d2;\u0130kinci k\u0131r\u0131l\u0131m;Second breakdown;dim")
    d(6) = d(6) & ";0;;kategori,malzeme,departman,category,material|Ortalama birim tutar;Average unit cost;main;qty;0"
    d(7) = ""
    d(7) = d(7) & TX("teslimat|Teslimat ve lojistik|Delivery and logistics|zaman|G\u00F6nderi/paket, teslim s\u00FCresi, hasar oran\u0131; b\u00F6lge, ara\u00E7|Shipments/parcels, delivery time, damage rate; region, vehicle|mai")
    d(7) = d(7) & TX("n;G\u00F6nderi / paket;Shipments / parcels;int;1;;paket,gonderi,koli,sevkiyat,parcel,shipment,package~date;Tarih;Date;date;1;;~time;Teslim s\u00FCresi;Delivery time;avg;0;;sure,teslim,dakika")
    d(7) = d(7) & TX(",saat,time,duration,lead~dmg;Hasar / iade;Damage / returns;small;0;;hasar,iade,kayip,damage,return,lost~x1;Ek \u00F6l\u00E7\u00FC;Extra measure;measure;0;;ucret,tutar,mesafe,km,fee,amount,distanc")
    d(7) = d(7) & TX("e~d1;Ana k\u0131r\u0131l\u0131m;Main breakdown;dim;0;;bolge,sehir,rota,region,city,route~d2;\u0130kinci k\u0131r\u0131l\u0131m;Second breakdown;dim;0;;arac,kurye,tasiyici,vehicle,courier,carrier|Hasar oran\u0131;Damage r")
    d(7) = d(7) & "ate;dmg;main;1"
    d(8) = ""
    d(8) = d(8) & TX("cagri|\u00C7a\u011Fr\u0131 merkezi ve destek|Contact centre and support|zaman|Talep say\u0131s\u0131, \u00E7\u00F6z\u00FCm s\u00FCresi, memnuniyet; kanal, konu|Ticket count, resolution time, satisfaction; channel, topic|main;")
    d(8) = d(8) & TX("Talep / \u00E7a\u011Fr\u0131 say\u0131s\u0131;Tickets / calls;int;0;;cagri,talep,bilet,adet,calls,tickets,count~date;Tarih;Date;date;1;;~time;\u00C7\u00F6z\u00FCm s\u00FCresi;Resolution time;avg;0;;sure,cozum,bekleme,dakika,t")
    d(8) = d(8) & TX("ime,resolution,wait~score;Memnuniyet;Satisfaction;rate;0;;memnuniyet,puan,skor,csat,nps,satisfaction,score~d1;Ana k\u0131r\u0131l\u0131m;Main breakdown;dim;0;;kanal,konu,kategori,channel,topic,ca")
    d(8) = d(8) & TX("tegory~d2;\u0130kinci k\u0131r\u0131l\u0131m;Second breakdown;dim;0;;temsilci,ekip,oncelik,agent,team,priority|")
    d(9) = ""
    d(9) = d(9) & TX("butce|B\u00FCt\u00E7e ve gider|Budget and spend|zaman|Ger\u00E7ekle\u015Fen, b\u00FCt\u00E7e, sapma; departman, gider kalemi|Actual, budget, variance; department, cost item|main;Ger\u00E7ekle\u015Fen;Actual;measure;1;;ge")
    d(9) = d(9) & TX("rceklesen,gider,harcama,tutar,actual,spend,expense~date;Tarih;Date;date;1;;~plan;B\u00FCt\u00E7e;Budget;plan;1;;butce,plan,hedef,budget~d1;Ana k\u0131r\u0131l\u0131m;Main breakdown;dim;0;;departman,birim,m")
    d(9) = d(9) & TX("erkez,department,cost centre,unit~d2;\u0130kinci k\u0131r\u0131l\u0131m;Second breakdown;dim;0;;kalem,hesap,kategori,item,account,category|")
    d(10) = ""
    d(10) = d(10) & TX("proje|Proje ve i\u015F takibi|Projects and tasks|zaman|\u0130\u015F say\u0131s\u0131 ya da efor, termin, durum, sorumlu|Task count or effort, due date, status, owner|date;Termin / biti\u015F tarihi;Due / end da")
    d(10) = d(10) & TX("te;date;1;;termin,bitis,teslim,due,end,deadline~main;Efor / saat (yoksa i\u015F say\u0131s\u0131);Effort / hours (else task count);any;0;;efor,saat,gun,puan,effort,hours,points~status;Durum;Statu")
    d(10) = d(10) & "s;status;0;;durum,asama,status,stage,state~d1;Sorumlu;Owner;dim;0;;sorumlu,atanan,kisi,ekip,owner,assignee,team|"
    d(11) = ""
    d(11) = d(11) & TX("genel|Genel \u00F6zet|General summary||Ana \u00F6l\u00E7\u00FC, tarih (varsa) ve iki k\u0131r\u0131l\u0131m|Main measure, date (if any) and two breakdowns|main;Ana \u00F6l\u00E7\u00FC;Main measure;measure;1;;~date;Tarih;Date;date;")
    d(11) = d(11) & TX("0;;~d1;Ana k\u0131r\u0131l\u0131m;Main breakdown;dim;0;;~d2;\u0130kinci k\u0131r\u0131l\u0131m;Second breakdown;dim;0;;|")
    OzTplDefs = d
End Function


' ---------- Sablondan kur ----------
' Sablon = sabit duzen + yuvalar. Yuvalar degerden bulunan rollerle dolar; tur kurali uymayan sutun onerilmez;
' ayni deger sinifindaki adaylar arasinda baslik yalnizca esitligi bozar. Onaylanan eslestirme sutun yapisina gore saklanir.
' Tanimlar Otooz_tdef.vba'da (HTML ile ortak oz_tpl.json'dan uretilir).

Private Function OzTplPart(ByVal t As Long, ByVal i As Long) As String
    Dim d As Variant, p As Variant
    d = OzTplDefs()
    p = Split(CStr(d(t)), "|")
    If i <= UBound(p) Then OzTplPart = CStr(p(i))
End Function


Private Function OzTplCount() As Long
    Dim d As Variant
    d = OzTplDefs()
    OzTplCount = UBound(d)
End Function


Private Function OzTplFind(ByVal id As String) As Long
    Dim t As Long
    For t = 1 To OzTplCount()
        If OzTplPart(t, 0) = id Then
            OzTplFind = t
            Exit Function
        End If
    Next t
End Function


' Yuva alani: 0 anahtar, 1 ad, 2 Ingilizce ad, 3 tur, 4 zorunlu, 5 toplama, 6 ipuclari
Private Function OzSlotF(ByVal t As Long, ByVal s As Long, ByVal i As Long) As String
    Dim sl As Variant, p As Variant
    sl = Split(OzTplPart(t, 6), "~")
    p = Split(CStr(sl(s - 1)), ";")
    If i <= UBound(p) Then OzSlotF = CStr(p(i))
End Function


Private Function OzSlotL(ByVal t As Long, ByVal s As Long) As String
    OzSlotL = OzSlotF(t, s, 1)
    If OtoEN() Then
        If Len(OzSlotF(t, s, 2)) > 0 Then OzSlotL = OzSlotF(t, s, 2)
    End If
End Function


Private Function OzTplNm(ByVal t As Long) As String
    OzTplNm = OzTplPart(t, 1)
    If OtoEN() Then
        If Len(OzTplPart(t, 2)) > 0 Then OzTplNm = OzTplPart(t, 2)
    End If
End Function


Private Function OzSlotN(ByVal t As Long) As Long
    Dim sl As Variant
    sl = Split(OzTplPart(t, 6), "~")
    OzSlotN = UBound(sl) + 1
End Function


Private Function OzHintHit(ByVal c As Long, ByVal hints As String) As Boolean
    Dim f As String, w As Variant, i As Long, x As String, toks As String
    If c = 0 Or Len(hints) = 0 Then Exit Function
    f = Fold(mPNames(c))
    toks = " "
    For i = 1 To Len(f)
        If Mid$(f, i, 1) Like "[a-z0-9]" Then
            toks = toks & Mid$(f, i, 1)
        Else
            toks = toks & " "
        End If
    Next i
    toks = toks & " "
    w = Split(hints, ",")
    For i = 0 To UBound(w)
        x = Fold(CStr(w(i)))
        If Len(x) >= 4 Then
            If InStr(f, x) > 0 Then
                OzHintHit = True
                Exit Function
            End If
        ElseIf Len(x) > 0 Then
            If InStr(toks, " " & x & " ") > 0 Then
                OzHintHit = True
                Exit Function
            End If
        End If
    Next i
End Function


Private Function OzIsNumCol(ByVal c As Long) As Boolean
    If mPUniq(c) < 2 Then Exit Function
    If mPKind(c) = K_NUM Then
        OzIsNumCol = OzOk(c)
    ElseIf mPKind(c) = K_CAT Then
        OzIsNumCol = OzOk(c)
    End If
End Function


' Dizi siralama: buyuk toplamdan kucuge (sel=1) ya da farkli deger sayisina gore (sel=2)
Private Sub OzSortCols(ByRef a() As Long, ByVal n As Long, ByVal sel As Long)
    Dim i As Long, j As Long, t As Long, x As Double, y As Double
    For i = 1 To n - 1
        For j = i + 1 To n
            If sel = 1 Then
                x = Abs(oSt(a(i), 2))
                y = Abs(oSt(a(j), 2))
            Else
                x = mPUniq(a(i))
                y = mPUniq(a(j))
            End If
            If y > x Then
                t = a(i)
                a(i) = a(j)
                a(j) = t
            End If
        Next j
    Next i
End Sub


Private Sub OzAddC(ByRef a() As Long, ByRef n As Long, ByVal c As Long)
    Dim i As Long
    If c <= 0 Then Exit Sub
    For i = 1 To n
        If a(i) = c Then Exit Sub
    Next i
    n = n + 1
    a(n) = c
End Sub


' Bir yuvanin k. deger sinifindaki adaylar; why: neden
Private Function OzTier(ByVal tp As String, ByVal k As Long, ByVal mainC As Long, ByRef a() As Long, ByRef why As String) As Long
    Dim n As Long, c As Long, r As Double, ms As Double
    ReDim a(1 To mPN + 1)
    If mainC > 0 Then ms = oSt(mainC, 2)
    Select Case tp
        Case "date"
            If k = 1 Then
                why = LX(TX("kay\u0131tlar\u0131n tarihi"))
                If tA(1) > 0 Then
                    OzAddC a, n, tA(1)
                ElseIf tA(3) > 0 And tA(2) = 0 Then
                    OzAddC a, n, tA(3)
                End If
            ElseIf k = 2 Then
                why = LX(TX("ba\u015Fka bir tarih s\u00FCtunu"))
                For c = 1 To mPN
                    If mPKind(c) = K_DATE And c <> tA(2) And mPUniq(c) > 0 Then OzAddC a, n, c
                Next c
                OzSortCols a, n, 2
            End If
        Case "move"
            If k = 1 Then
                why = LX(TX("kay\u0131t tarihi (ya\u015F hesab\u0131)"))
                OzAddC a, n, tA(3)
            End If
        Case "expiry"
            If k = 1 Then
                why = LX("ileriye uzanan tarihler")
                OzAddC a, n, tA(2)
            End If
        Case "snap"
            If k = 1 And tA(13) = 1 Then
                why = LX(TX("az say\u0131da tarih, her tarihte ayn\u0131 kalemler"))
                OzAddC a, n, tA(1)
            End If
        Case "measure"
            If k = 1 Then
                why = LX(TX("otomatik okumada ana \u00F6l\u00E7\u00FC"))
                If tA(4) > 0 Then
                    If Not OzRate(tA(4)) Then OzAddC a, n, tA(4)
                End If
            ElseIf k = 2 Then
                why = LX(TX("en b\u00FCy\u00FCk toplam"))
                For c = 1 To mPN
                    If OzIsNumCol(c) And mPKind(c) = K_NUM Then
                        If Not OzRate(c) Then OzAddC a, n, c
                    End If
                Next c
                OzSortCols a, n, 1
            End If
        Case "plan"
            If k = 1 Then
                why = LX(TX("ana \u00F6l\u00E7\u00FCyle birlikte gidiyor, daha yuvarlak say\u0131lar"))
                OzAddC a, n, tA(5)
            ElseIf k = 2 And mainC > 0 And ms <> 0 Then
                why = LX(TX("toplam\u0131 ana \u00F6l\u00E7\u00FCye yak\u0131n"))
                For c = 1 To mPN
                    If c <> mainC And OzIsNumCol(c) And mPKind(c) = K_NUM Then
                        If Not OzRate(c) And Abs(oSt(c, 2) / ms - 1) <= 0.6 Then
                            If OzCorr(c, mainC, r) Then
                                If r >= 0.5 Then OzAddC a, n, c
                            End If
                        End If
                    End If
                Next c
            End If
        Case "int", "qty"
            If tp = "qty" And k = 1 Then
                why = LX("otomatik okumada miktar")
                OzAddC a, n, tA(6)
            ElseIf (tp = "int" And k = 1) Or (tp = "qty" And k = 2) Then
                why = LX(TX("tam say\u0131, toplanabilir"))
                For c = 1 To mPN
                    If OzIsNumCol(c) Then
                        If Not OzRate(c) And oSt(c, 6) >= 0.95 Then OzAddC a, n, c
                    End If
                Next c
                OzSortCols a, n, 1
            End If
        Case "small"
            If k = 1 Then
                why = LX(TX("ana \u00F6l\u00E7\u00FCyle birlikte artan k\u00FC\u00E7\u00FCk say\u0131m"))
                OzAddC a, n, tA(12)
            ElseIf k = 2 And mainC > 0 And ms <> 0 Then
                why = LX(TX("tam say\u0131, ana \u00F6l\u00E7\u00FCden \u00E7ok k\u00FC\u00E7\u00FCk"))
                For c = 1 To mPN
                    If c <> mainC And OzIsNumCol(c) Then
                        If Not OzRate(c) And oSt(c, 6) >= 0.95 And oSt(c, 2) > 0 And oSt(c, 2) < ms * 0.3 Then OzAddC a, n, c
                    End If
                Next c
                OzSortCols a, n, 1
            End If
        Case "avg", "rate", "any"
            If (tp = "avg" And k = 1) Or (tp = "rate" And k = 2) Then
                why = LX(TX("kesirli, dar da\u011F\u0131l\u0131ml\u0131 \u00F6l\u00E7\u00FCm (ortalamas\u0131 al\u0131n\u0131r)"))
                For c = 1 To mPN
                    If OzIsNumCol(c) Then
                        If OzMeanLike(c) Then OzAddC a, n, c
                    End If
                Next c
            ElseIf tp = "rate" And k = 1 Then
                why = LX("oran ya da puan gibi")
                For c = 1 To mPN
                    If OzIsNumCol(c) Then
                        If OzRate(c) Then OzAddC a, n, c
                    End If
                Next c
            ElseIf (tp = "avg" And k = 2) Or (tp = "any" And k = 1) Then
                why = LX(TX("say\u0131 s\u00FCtunu"))
                For c = 1 To mPN
                    If OzIsNumCol(c) Then OzAddC a, n, c
                Next c
            End If
        Case "price"
            If k = 1 Then
                why = LX(TX("kesirli birim de\u011Fer (de\u011Fer = miktar \u00D7 birim)"))
                OzAddC a, n, tA(7)
            End If
        Case "value"
            If k = 1 Then
                why = LX(TX("miktar \u00D7 birim ile ayn\u0131"))
                OzAddC a, n, tA(8)
            End If
        Case "thr"
            If k = 1 Then
                why = LX(TX("miktar baz\u0131 sat\u0131rlarda bunun alt\u0131nda"))
                OzAddC a, n, tA(9)
            End If
        Case "item"
            If k = 1 Then
                why = LX(TX("neredeyse her sat\u0131rda farkl\u0131"))
                OzAddC a, n, tA(10)
            End If
        Case "status"
            If k = 1 Then
                why = LX(TX("az say\u0131da farkl\u0131 de\u011Fer"))
                For c = 1 To mPN
                    If OzIsDim(c) And mPKind(c) <> K_ID And mPUniq(c) >= 2 And mPUniq(c) <= 8 Then OzAddC a, n, c
                Next c
            End If
        Case "dim"
            If k = 1 Then
                why = LX(TX("ana \u00F6l\u00E7\u00FCy\u00FC en iyi a\u00E7\u0131kl\u0131yor"))
                For c = 1 To tND
                    OzAddC a, n, tDims(c)
                Next c
            ElseIf k = 2 Then
                why = LX(TX("kategori s\u00FCtunu"))
                For c = 1 To mPN
                    If OzIsDim(c) And mPKind(c) <> K_ID And mPUniq(c) >= 2 And mPUniq(c) <= 200 Then OzAddC a, n, c
                Next c
            End If
    End Select
    OzTier = n
End Function


' Otomatik okumanin rolleri: tA(1) tarih, 2 ileri tarih, 3 kayit tarihi, 4 ana olcu, 5 plan, 6 miktar, 7 birim, 8 deger, 9 esik, 10 kalem, 11 veri turu (1 stok, 2 zaman, 3 liste), 12 alt oran payi, 13 donemli
Private Sub OzTplBase()
    Dim k As Long
    OzRoles ""
    tA(1) = oDate
    tA(2) = oExp
    tA(3) = oMove
    tA(4) = oMain
    tA(5) = oTgt
    tA(6) = oQty
    tA(7) = oPrice
    tA(8) = oVal
    tA(9) = oMin
    tA(10) = oItem
    If oProf = "stok" Then
        tA(11) = 1
    ElseIf oProf = "zaman" Then
        tA(11) = 2
    Else
        tA(11) = 3
    End If
    tA(12) = 0
    If oNR > 0 Then tA(12) = oRNum(1)
    tA(13) = 0
    If oSeries Then tA(13) = 1
    tND = oND
    For k = 1 To 4
        tDims(k) = oDims(k)
    Next k
End Sub


Private Function OzSlotPri(ByVal t As Long, ByVal s As Long) As Long
    Dim tp As String
    tp = OzSlotF(t, s, 3)
    If OzSlotF(t, s, 0) = "main" Then
        OzSlotPri = -1
    Else
        Select Case tp
            Case "snap", "expiry", "qty": OzSlotPri = 0
            Case "item", "thr", "price", "value": OzSlotPri = 1
            Case "date": OzSlotPri = 2
            Case "move": OzSlotPri = 3
            Case Else: OzSlotPri = 4
        End Select
    End If
    If OzSlotF(t, s, 4) = "1" Then OzSlotPri = OzSlotPri - 10
End Function


' Otomatik eslestirme: mp(s) sutun, wy(s) neden; donus: uyum (0..1)
Private Function OzTplAuto(ByVal t As Long, ByRef mp() As Long, ByRef wy() As String) As Double
    Dim ns As Long, ord() As Long, i As Long, j As Long, tmp As Long, s As Long, k As Long, n As Long, a() As Long, why As String, used As String
    Dim mainC As Long, pick As Long, hit As Long, w As Double, sc As Double, ws As Double, tp As String, top As Double, e() As Double, anySpec As Boolean, fit As Double, prof As String
    ns = OzSlotN(t)
    ReDim mp(1 To ns)
    ReDim wy(1 To ns)
    ReDim ord(1 To ns)
    For i = 1 To ns
        ord(i) = i
    Next i
    For i = 1 To ns - 1
        For j = i + 1 To ns
            If OzSlotPri(t, ord(j)) < OzSlotPri(t, ord(i)) Then
                tmp = ord(i)
                ord(i) = ord(j)
                ord(j) = tmp
            End If
        Next j
    Next i
    used = ","
    For i = 1 To ns
        s = ord(i)
        tp = OzSlotF(t, s, 3)
        If tp = "measure" Or tp = "date" Or tp = "dim" Or tp = "any" Or tp = "status" Then
            w = 0.5
        Else
            w = 1
            anySpec = True
        End If
        ws = ws + w
        For k = 1 To 3
            n = OzTier(tp, k, mainC, a, why)
            ' kullanilmislari cikar
            j = 0
            For tmp = 1 To n
                If InStr(used, "," & a(tmp) & ",") = 0 Then
                    j = j + 1
                    a(j) = a(tmp)
                End If
            Next tmp
            n = j
            If n > 0 Then
                pick = a(1)
                hit = 0
                If tp = "dim" And k = 1 And mainC > 0 Then
                    ' kirilimda sira aciklama payindan; yalniz cok yakin olanlar esit
                    ReDim e(1 To n)
                    top = -1
                    For j = 1 To n
                        e(j) = OzEta(a(j), mainC)
                        If e(j) > top Then
                            top = e(j)
                            pick = a(j)
                        End If
                    Next j
                    For j = 1 To n
                        If e(j) >= top - 0.02 And hit = 0 Then
                            If OzHintHit(a(j), OzSlotF(t, s, 6)) Then hit = a(j)
                        End If
                    Next j
                Else
                    For j = 1 To n
                        If hit = 0 Then
                            If OzHintHit(a(j), OzSlotF(t, s, 6)) Then hit = a(j)
                        End If
                    Next j
                End If
                If hit > 0 And hit <> pick Then
                    pick = hit
                    why = why & LX(TX(" \u00B7 e\u015Fitli\u011Fi ba\u015Fl\u0131k bozdu"))
                End If
                mp(s) = pick
                wy(s) = why
                used = used & pick & ","
                If OzSlotF(t, s, 0) = "main" Then mainC = pick
                If k = 1 Then
                    sc = sc + w
                Else
                    sc = sc + w * 0.5
                End If
                Exit For
            End If
        Next k
    Next i
    If ws > 0 Then fit = sc / ws
    prof = OzTplPart(t, 3)
    If prof = "stok" And tA(11) <> 1 Then fit = fit * 0.4
    If prof <> "stok" And tA(11) = 1 Then fit = fit * 0.6
    If prof = "zaman" And tA(1) = 0 And tA(11) <> 1 Then fit = fit * 0.5
    If prof = "liste" And tA(11) = 2 Then fit = fit * 0.7
    If Len(prof) = 0 Or (Not anySpec And Not (prof = "liste" And tA(11) = 3)) Then
        If fit > 0.55 Then fit = 0.55
    End If
    If fit > 1 Then fit = 1
    OzTplAuto = fit
End Function


Private Function OzTplMissing(ByVal t As Long, ByRef mp() As Long) As String
    Dim s As Long, m As String
    For s = 1 To OzSlotN(t)
        If OzSlotF(t, s, 4) = "1" And mp(s) = 0 Then
            If Len(m) > 0 Then m = m & ", "
            m = m & IIf(OtoEN(), LCase$(OzSlotL(t, s)), LowerTrText(OzSlotL(t, s)))
        End If
    Next s
    OzTplMissing = m
End Function


Private Function OzSlotCol(ByVal t As Long, ByRef mp() As Long, ByVal key As String) As Long
    Dim s As Long
    For s = 1 To OzSlotN(t)
        If OzSlotF(t, s, 0) = key Then
            OzSlotCol = mp(s)
            Exit Function
        End If
    Next s
End Function


' Eslestirmeyi rollere uygula (otomatik okumanin ustune)
Private Sub OzTplApply(ByVal t As Long, ByRef mp() As Long)
    Dim s As Long, k As Long, c As Long, key As String, ag As String, rs As Variant, rp As Variant, a As Long, b As Long, used As String, nd As Long, nDims(1 To 4) As Long
    Dim prof As String, kk As Variant
    prof = OzTplPart(t, 3)
    If Len(prof) = 0 Then prof = oProf
    oProf = prof
    oNotes = ""
    oNR = 0
    oNX = 0
    used = ","
    For s = 1 To OzSlotN(t)
        If mp(s) > 0 Then used = used & mp(s) & ","
    Next s
    If prof = "stok" Then
        oQty = OzSlotCol(t, mp, "qty")
        oPrice = OzSlotCol(t, mp, "price")
        oVal = OzSlotCol(t, mp, "value")
        oMin = OzSlotCol(t, mp, "thr")
        oMove = OzSlotCol(t, mp, "move")
        oExp = OzSlotCol(t, mp, "expiry")
        oItem = OzSlotCol(t, mp, "item")
        oDate = OzSlotCol(t, mp, "snap")
        oSeries = (oDate > 0)
        If oVal > 0 Then oMain = oVal Else oMain = oQty
        oAgg = "sum"
        oTgt = 0
    Else
        oMain = OzSlotCol(t, mp, "main")
        oDate = OzSlotCol(t, mp, "date")
        oTgt = OzSlotCol(t, mp, "plan")
        oSeries = False
        oQty = 0
        oPrice = 0
        oVal = 0
        oMin = 0
        oMove = 0
        oExp = 0
        If oMain = 0 Then
            oAgg = "count"
        Else
            oAgg = ""
            For s = 1 To OzSlotN(t)
                If OzSlotF(t, s, 0) = "main" Then oAgg = OzSlotF(t, s, 5)
            Next s
            If Len(oAgg) = 0 Then oAgg = OzAggOf(oMain)
        End If
        If oProf = "zaman" And oDate = 0 Then oProf = "liste"
        ' Oranlar
        If Len(OzTplPart(t, 7)) > 0 Then
            rs = Split(OzTplPart(t, 7), "~")
            For k = 0 To UBound(rs)
                rp = Split(CStr(rs(k)), ";")
                a = OzSlotCol(t, mp, CStr(rp(2)))
                b = OzSlotCol(t, mp, CStr(rp(3)))
                If a > 0 And b > 0 And oNR < 2 Then
                    oNR = oNR + 1
                    oRLab(oNR) = T2(CStr(rp(0)), CStr(rp(1)))
                    oRNum(oNR) = a
                    oRDen(oNR) = b
                    oRPct(oNR) = (CStr(rp(4)) = "1")
                End If
            Next k
        End If
        ' Ek olculer (yuzde oranin payi ayrica gosterilmez)
        For s = 1 To OzSlotN(t)
            key = OzSlotF(t, s, 0)
            c = mp(s)
            If c > 0 And key <> "main" And key <> "date" And key <> "plan" And key <> "d1" And key <> "d2" And key <> "d3" And key <> "status" And oNX < 4 Then
                a = 0
                For k = 1 To oNR
                    If oRNum(k) = c And oRPct(k) Then a = 1
                Next k
                If a = 0 Then
                    oNX = oNX + 1
                    oExtra(oNX) = c
                    ag = OzSlotF(t, s, 5)
                    If Len(ag) = 0 Then ag = OzAggOf(c)
                    oXAgg(oNX) = ag
                End If
            End If
        Next s
    End If
    ' Kirilimlar: sablonun yuvalari once, sonra otomatik siradan
    For Each kk In Array("status", "d1", "d2", "d3")
        c = OzSlotCol(t, mp, CStr(kk))
        If c > 0 And nd < 4 Then
            nd = nd + 1
            nDims(nd) = c
        End If
    Next kk
    For k = 1 To tND
        c = tDims(k)
        If nd < 4 And InStr(used, "," & c & ",") = 0 Then
            a = 0
            For s = 1 To nd
                If nDims(s) = c Then a = 1
            Next s
            If a = 0 Then
                nd = nd + 1
                nDims(nd) = c
            End If
        End If
    Next k
    oND = nd
    For k = 1 To 4
        oDims(k) = 0
    Next k
    For k = 1 To nd
        oDims(k) = nDims(k)
    Next k
    oTplName = OzTplNm(t)
    oTplInfo = ""
    For s = 1 To OzSlotN(t)
        If mp(s) > 0 Then oTplInfo = oTplInfo & TX(" \u00B7 ") & IIf(OtoEN(), LCase$(OzSlotL(t, s)), LowerTrText(OzSlotL(t, s))) & ": " & mPNames(mp(s))
    Next s
End Sub


Private Function OzSig() As String
    Dim c As Long, s As String
    For c = 1 To mPN
        s = s & mPNames(c) & ":" & mPKind(c) & "|"
    Next c
    OzSig = s
End Function


Private Sub OzTplSave(ByVal t As Long, ByRef mp() As Long)
    Dim s As Long, v As String
    v = OzTplPart(t, 0)
    For s = 1 To OzSlotN(t)
        v = v & "|" & OzSlotF(t, s, 0) & "="
        If mp(s) > 0 Then v = v & mPNames(mp(s))
    Next s
    On Error Resume Next
    SaveSetting "Otopano", "OzSablon", OzSigKey(), v
    Err.Clear
End Sub


' Kayit anahtari kisa olsun: imzanin sayisal ozeti
Private Function OzSigKey() As String
    Dim s As String, i As Long, h As Double
    s = OzSig()
    For i = 1 To Len(s)
        h = h * 31 + AscW(Mid$(s, i, 1))
        h = h - Int(h / 2147483647#) * 2147483647#
    Next i
    OzSigKey = "S" & Format$(h, "0") & "_" & mPN
End Function


Private Function OzTplLoad(ByRef t As Long, ByRef mp() As Long) As Boolean
    Dim v As String, p As Variant, i As Long, s As Long, kv As Variant
    On Error Resume Next
    v = GetSetting("Otopano", "OzSablon", OzSigKey(), "")
    Err.Clear
    On Error GoTo 0
    If Len(v) = 0 Then Exit Function
    p = Split(v, "|")
    t = OzTplFind(CStr(p(0)))
    If t = 0 Then Exit Function
    ReDim mp(1 To OzSlotN(t))
    For i = 1 To UBound(p)
        kv = Split(CStr(p(i)), "=")
        If UBound(kv) >= 1 Then
            If Len(CStr(kv(1))) > 0 Then
                For s = 1 To OzSlotN(t)
                    If OzSlotF(t, s, 0) = CStr(kv(0)) Then mp(s) = ProfileIndex(CStr(kv(1)))
                Next s
            End If
        End If
    Next i
    OzTplLoad = (Len(OzTplMissing(t, mp)) = 0)
End Function


' Yuva turune uyan sutunlar (acilir liste)
Private Function OzSlotFits(ByVal tp As String, ByVal c As Long) As Boolean
    Select Case tp
        Case "date", "move", "expiry", "snap"
            OzSlotFits = (mPKind(c) = K_DATE)
        Case "item"
            OzSlotFits = OzIsDim(c)
        Case "dim", "status"
            OzSlotFits = OzIsDim(c) And mPKind(c) <> K_ID
        Case Else
            OzSlotFits = OzIsNumCol(c) Or mPKind(c) = K_NUM
    End Select
End Function


Public Sub X_SablondanKur()
    Dim ws As Object, t As Long, mp() As Long, wy() As String, fit() As Double, ord() As Long, i As Long, j As Long, tmp As Long, s As String, ans As String, n As Long, miss As String
    On Error GoTo Fail
    Set ws = Application.ActiveSheet
    If CStr(ws.Range("Z1").Value) = "OTOPANO_ESLESTIRME" Then
        OzTplFromSheet ws
        Exit Sub
    End If
    If Not ProfileActive() Then Exit Sub
    OzTplBase
    ' Kayitli eslestirme
    If OzTplLoad(t, mp) Then
        Select Case AskThree(LX(TX("Bu s\u00FCtun yap\u0131s\u0131 i\u00E7in kay\u0131tl\u0131 \u015Fablon var: ")) & OzTplNm(t) & vbCrLf & vbCrLf & LX("Evet: onunla kur") & vbCrLf & LX(TX("Hay\u0131r: yeniden se\u00E7")))
            Case 1
                OzTplApply t, mp
                OzBuildSheet
                Exit Sub
            Case 3
                Exit Sub
        End Select
    End If
    n = OzTplCount()
    ReDim fit(1 To n)
    ReDim ord(1 To n)
    For t = 1 To n
        fit(t) = OzTplAuto(t, mp, wy)
        If Len(OzTplMissing(t, mp)) > 0 Then fit(t) = -1
        ord(t) = t
    Next t
    For i = 1 To n - 1
        For j = i + 1 To n
            If fit(ord(j)) > fit(ord(i)) Then
                tmp = ord(i)
                ord(i) = ord(j)
                ord(j) = tmp
            End If
        Next j
    Next i
    s = LX(TX("Hangi \u015Fablonla kuray\u0131m? (uyum yaln\u0131z de\u011Ferlerden hesapland\u0131)")) & vbCrLf
    For i = 1 To n
        t = ord(i)
        If fit(t) >= 0 Then
            s = s & i & " = " & OzTplNm(t) & T2(LX(" (uyum %") & Format$(fit(t) * 100, "0") & ")", " (fit " & Format$(fit(t) * 100, "0") & "%)") & vbCrLf
        Else
            OzTplAuto t, mp, wy
            s = s & i & " = " & OzTplNm(t) & T2(LX(" (kurulamaz: ") & OzTplMissing(t, mp) & LX(" yok)"), " (cannot build: " & OzTplMissing(t, mp) & " missing)") & vbCrLf
        End If
    Next i
    If Not AskTextUI(s, "1", ans) Then Exit Sub
    If Not IsDigitsOnly(Trim$(ans)) Then Exit Sub
    i = CLng(Trim$(ans))
    If i < 1 Or i > n Then Exit Sub
    t = ord(i)
    OzTplAuto t, mp, wy
    OzTplSheet t, mp, wy
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub


' Eslestirme sayfasi: her yuva icin acilir liste; dugmeye yeniden basinca uygulanir
Private Sub OzTplSheet(ByVal t As Long, ByRef mp() As Long, ByRef wy() As String)
    Dim sh As Object, s As Long, c As Long, r As Long, lc As Long, n As Long, tp As String
    Application.ScreenUpdating = False
    Set sh = NewReport(T2(TX("E\u015Fle\u015Ftirme"), "Mapping"))
    sh.Cells.Font.Size = 10
    sh.Columns("A").ColumnWidth = 2
    sh.Columns("B").ColumnWidth = 28
    sh.Columns("C").ColumnWidth = 26
    sh.Columns("D").ColumnWidth = 60
    sh.Range("B1").Value = LX(TX("'S\u00FCtunlar\u0131 e\u015Fle\u015Ftir: ")) & OzTplNm(t)
    sh.Range("B1").Font.Size = 16
    sh.Range("B1").Font.Bold = True
    sh.Range("B2").Value = LX(TX("'Program\u0131n \u00F6nerisi sar\u0131 h\u00FCcrelerde. Yanl\u0131\u015F olan\u0131 listeden de\u011Fi\u015Ftir, sonra \u015Feritte Otopano > \u00D6zet > \u015Eablondan kur d\u00FC\u011Fmesine yeniden bas. * zorunlu."))
    sh.Range("B2").Font.Color = RGB(110, 108, 104)
    sh.Range("B4").Value = LX("'Yuva")
    sh.Range("C4").Value = LX(TX("'S\u00FCtun"))
    sh.Range("D4").Value = LX("'Neden")
    sh.Range("B4:D4").Font.Bold = True
    For s = 1 To OzSlotN(t)
        r = 4 + s
        tp = OzSlotF(t, s, 3)
        sh.Cells(r, 2).Value = "'" & OzSlotL(t, s) & IIf(OzSlotF(t, s, 4) = "1", " *", "")
        sh.Cells(r, 5).Value = "'" & OzSlotF(t, s, 0)
        If mp(s) > 0 Then
            sh.Cells(r, 3).Value = "'" & mPNames(mp(s))
            sh.Cells(r, 4).Value = "'" & wy(s)
        Else
            sh.Cells(r, 3).Value = T2("(yok)", "(none)")
        End If
        sh.Cells(r, 3).Interior.Color = RGB(255, 247, 214)
        ' Uygun sutunlar listesi
        lc = 27 + s
        sh.Cells(1, lc).Value = T2("(yok)", "(none)")
        n = 1
        For c = 1 To mPN
            If OzSlotFits(tp, c) Then
                n = n + 1
                sh.Cells(n, lc).Value = "'" & mPNames(c)
            End If
        Next c
        On Error Resume Next
        sh.Cells(r, 3).Validation.Delete
        sh.Cells(r, 3).Validation.Add Type:=3, AlertStyle:=1, Formula1:="=" & OA(1, lc) & ":" & OA(n, lc)
        Err.Clear
        On Error GoTo 0
    Next s
    sh.Columns("E").Hidden = True
    sh.Range("Z1").Value = "OTOPANO_ESLESTIRME"
    sh.Range("Z2").Value = "'" & OzTplPart(t, 0)
    sh.Range("Z3").Value = "'" & mPWs.Name
    sh.Range("Z4").Value = "'" & mPWs.Cells(mPFirst, mPCol1).Address(False, False)
    sh.Activate
    sh.Range("C5").Select
    Application.ScreenUpdating = True
End Sub


Private Sub OzTplFromSheet(ByVal sh As Object)
    Dim t As Long, src As Object, mp() As Long, s As Long, r As Long, nm As String, miss As String, bad As String, k As Long
    t = OzTplFind(CStr(sh.Range("Z2").Value))
    If t = 0 Then Exit Sub
    On Error Resume Next
    Set src = sh.Parent.Worksheets(CStr(sh.Range("Z3").Value))
    Err.Clear
    On Error GoTo 0
    If src Is Nothing Then
        Say LX(TX("Kaynak sayfa bulunamad\u0131: ")) & CStr(sh.Range("Z3").Value)
        Exit Sub
    End If
    src.Activate
    src.Range(CStr(sh.Range("Z4").Value)).Select
    If Not ProfileActive() Then Exit Sub
    OzTplBase
    ReDim mp(1 To OzSlotN(t))
    For s = 1 To OzSlotN(t)
        nm = Trim$(CStr(sh.Cells(4 + s, 3).Value))
        If Len(nm) > 0 And nm <> "(yok)" And nm <> "(none)" Then
            k = ProfileIndex(nm)
            If k = 0 Then
                bad = bad & nm & " "
            ElseIf Not OzSlotFits(OzSlotF(t, s, 3), k) Then
                bad = bad & OzSlotL(t, s) & " (" & nm & ") "
            Else
                mp(s) = k
            End If
        End If
    Next s
    miss = OzTplMissing(t, mp)
    If Len(bad) > 0 Or Len(miss) > 0 Then
        sh.Activate
        Say LX(TX("E\u015Fle\u015Ftirme kurulamad\u0131.")) & IIf(Len(miss) > 0, vbCrLf & LX("Eksik: ") & miss, "") & IIf(Len(bad) > 0, vbCrLf & LX(TX("T\u00FCr\u00FC uymayan: ")) & bad, "")
        Exit Sub
    End If
    OzTplSave t, mp
    OzTplApply t, mp
    OzBuildSheet
End Sub



' ---------- Sutun secimi: once deger, sonra baslik ----------
' Hazir panolar ve raporlar sutun secerken iki kaynaga birlikte bakar (tarayici surumundeki rolepick.js ile ayni kural):
' 1) Deger: rol verinin kendisinden cikar (OzRoles: ana olcu, plan/hedef, miktar, stok degeri, kirilim gucu, kalem).
' 2) Baslik: kelime ipucu yalniz degeri ayni role uyan adaylar arasinda sirayi belirler ya da
'    deger kontrolu tek basina yetmediginde daha gevsek bir deger kontrolunu yeterli kilar.
' Baslik tek basina bir sutunu sectiremez.

' Rolleri bir kez hesaplar (ayni tablo icin yeniden hesaplamaz)
Private Function RpReady() As Boolean
    Dim k As String
    If mPN = 0 Then Exit Function
    k = mPN & "|" & mPFirst & "|" & mPLast & "|" & mPNames(1) & "|" & mPNames(mPN)
    If k <> mRpKey Then
        mRpKey = k
        mRpOk = False
        On Error Resume Next
        OzRoles ""
        If Err.Number = 0 Then mRpOk = True
        Err.Clear
        On Error GoTo 0
    End If
    RpReady = mRpOk
End Function


Private Function RpHint(ByVal c As Long, ByVal w As String) As Boolean
    If c < 1 Or Len(w) = 0 Then Exit Function
    RpHint = InStr(" " & FoldTr(mPNames(c)), " " & w) > 0
End Function


' Aday dizisinden: ipucu kelimeleri oncelik sirasiyla; hicbiri uymazsa ilk aday
Private Function RpFirst(ByRef cand() As Long, ByVal n As Long, ByVal words As String) As Long
    Dim w As Variant, i As Long, j As Long
    If n = 0 Then Exit Function
    w = Split(words, ",")
    For i = 0 To UBound(w)
        For j = 1 To n
            If RpHint(cand(j), CStr(w(i))) Then
                RpFirst = cand(j)
                Exit Function
            End If
        Next j
    Next i
    RpFirst = cand(1)
End Function


Private Sub RpAdd(ByRef cand() As Long, ByRef n As Long, ByVal c As Long)
    Dim j As Long
    If c < 1 Then Exit Sub
    For j = 1 To n
        If cand(j) = c Then Exit Sub
    Next j
    n = n + 1
    cand(n) = c
End Sub


Private Function RpIsRef(ByVal c As Long) As Boolean
    RpIsRef = (c = oTgt Or c = oMin Or c = oMax)
End Function


' Olculeri buyukluge gore sirali ekler (plan ve esik haric). role: money, qty, level, value
Private Sub RpMeasures(ByVal role As String, ByRef cand() As Long, ByRef n As Long)
    Dim c As Long, i As Long, j As Long, t As Long, ord() As Long, m As Long, lead As Long, ls As Double, sc() As Double, x As Double
    ReDim ord(1 To mPN)
    For c = 1 To mPN
        If mPKind(c) = K_NUM And mPUniq(c) > 1 And Not RpIsRef(c) Then
            m = m + 1
            ord(m) = c
        End If
    Next c
    ' Tarayicidaki rankColumns ile ayni sira: deger puani (rol, buyukluk), baslik en cok +3
    ReDim sc(1 To mPN)
    For i = 1 To m
        sc(i) = RpMeasureScore(ord(i))
    Next i
    For i = 1 To m - 1
        For j = i + 1 To m
            If sc(j) > sc(i) Then
                t = ord(i): ord(i) = ord(j): ord(j) = t
                x = sc(i): sc(i) = sc(j): sc(j) = x
            End If
        Next j
    Next i
    Select Case role
        Case "qty"
            RpAdd cand, n, oQty
            For i = 1 To m
                If oSt(ord(i), 6) >= 0.95 And Not OzRate(ord(i)) Then RpAdd cand, n, ord(i)
            Next i
        Case "level"
            For i = 1 To m
                If OzMeanLike(ord(i)) Or (oSt(ord(i), 4) > 0 And oSt(ord(i), 9) < 0.6 And oSt(ord(i), 6) < 0.95) Then RpAdd cand, n, ord(i)
            Next i
        Case Else
            ' Ana olcu ve onunla ayni buyuklukte (toplami en az onda biri) toplanan olculer; baslik ipucu yalniz bunlar arasinda secer
            lead = oMain
            If role = "value" And oVal > 0 Then lead = oVal
            RpAdd cand, n, lead
            If lead > 0 Then
                ls = Abs(oSt(lead, 2))
                For i = 1 To m
                    If ls > 0 And mPSum(ord(i)) And Not OzRate(ord(i)) Then
                        If Abs(oSt(ord(i), 2)) >= ls * 0.1 Then RpAdd cand, n, ord(i)
                    End If
                Next i
            End If
    End Select
    If n = 0 Then
        For i = 1 To m
            RpAdd cand, n, ord(i)
        Next i
    End If
End Sub


Public Function RpPickM(ByVal words As String, ByVal role As String) As Long
    Dim cand() As Long, n As Long
    If Not RpReady() Then
        RpPickM = WordCol(K_NUM, words, 0)
        Exit Function
    End If
    ReDim cand(1 To mPN + 4)
    RpMeasures role, cand, n
    If n = 0 Then
        RpPickM = WordCol(K_NUM, words, 0)
    Else
        RpPickM = RpFirst(cand, n, words)
    End If
End Function


' role: group (az degerli, ana olcuyu en iyi aciklayan), entity (cok degerli kalem), status (2-8 deger)
Public Function RpPickD(ByVal words As String, ByVal role As String, ByVal avoid As Long) As Long
    Dim cand() As Long, n As Long, c As Long, k As Long, ord() As Long, m As Long
    If Not RpReady() Then
        RpPickD = WordCol(K_CAT, words, avoid)
        Exit Function
    End If
    ReDim cand(1 To mPN + 8)
    RpDimOrder ord, m
    Select Case role
        Case "entity"
            If oItem <> avoid Then RpAdd cand, n, oItem
            For k = 1 To m
                If ord(k) <> avoid And mPUniq(ord(k)) > 20 Then RpAdd cand, n, ord(k)
            Next k
        Case "status"
            For k = 1 To m
                If ord(k) <> avoid And mPUniq(ord(k)) <= 8 Then RpAdd cand, n, ord(k)
            Next k
        Case Else
            For k = 1 To m
                If ord(k) <> avoid And ord(k) <> oItem And mPUniq(ord(k)) <= 30 Then RpAdd cand, n, ord(k)
            Next k
    End Select
    If n = 0 Then
        For k = 1 To m
            If ord(k) <> avoid Then RpAdd cand, n, ord(k)
        Next k
    End If
    If n = 0 Then
        RpPickD = WordCol(K_CAT, words, avoid)
    Else
        RpPickD = RpFirst(cand, n, words)
    End If
End Function


' Plan / hedef: degerden (OzRoles). Deger yetmezse adi plan gibi olan sutun gevsek deger kontrolunu gecerse.
Public Function RpGoal(ByVal m As Long) As Long
    Dim c As Long, r As Double, q As Double
    If m < 1 Then Exit Function
    If Not RpReady() Then Exit Function
    If oTgt > 0 And oTgt <> m And (oMain = m Or oMain = 0) Then
        RpGoal = oTgt
        Exit Function
    End If
    If oSt(m, 2) = 0 Then Exit Function
    For c = 1 To mPN
        If mPKind(c) = K_NUM And c <> m And mPUniq(c) > 1 And Not OzRate(c) Then
            If WordHit(FoldTr(mPNames(c)), "hedef,butce,plan,target,budget,forecast,tahmin,kota,quota") Then
                q = oSt(c, 2) / oSt(m, 2)
                If q >= 0.3 And q <= 3 Then
                    If OzCorr(c, m, r) Then
                        If r >= 0.6 Then
                            RpGoal = c
                            Exit Function
                        End If
                    End If
                End If
            End If
        End If
    Next c
End Function


' Yas: tam sayi, 14-80 arasi, ortalama 20-60; adi yas ise 0-120 yeter
Public Function RpAge() As Long
    Dim c As Long, firstOk As Long
    If Not RpReady() Then Exit Function
    For c = 1 To mPN
        If mPKind(c) = K_NUM And mPUniq(c) >= 5 And oSt(c, 1) > 0 Then
            If oSt(c, 6) >= 0.95 And oSt(c, 4) >= 14 And oSt(c, 5) <= 80 And oSt(c, 3) >= 20 And oSt(c, 3) <= 60 Then
                If RpHint(c, "yas") Or RpHint(c, "age") Then
                    RpAge = c
                    Exit Function
                End If
                If firstOk = 0 Then firstOk = c
            End If
        End If
    Next c
    If firstOk > 0 Then
        RpAge = firstOk
        Exit Function
    End If
    For c = 1 To mPN
        If mPKind(c) = K_NUM And oSt(c, 1) > 0 Then
            If (RpHint(c, "yas") Or RpHint(c, "age")) And oSt(c, 4) >= 0 And oSt(c, 5) <= 120 Then
                RpAge = c
                Exit Function
            End If
        End If
    Next c
End Function


Public Function RpStatus(ByVal fallback As Long) As Long
    RpStatus = RpPickD("durum,status,asama,stage", "status", 0)
    If RpStatus = 0 Then RpStatus = fallback
End Function


' Hazir pano ve raporlarin deger rolleri: olcu|kirilim
Public Function RpRoleOf(ByVal id As String) As String
    Select Case id
        Case "satis", "musteri", "proje", "satinalma": RpRoleOf = "money|entity"
        Case "operasyon", "uretim": RpRoleOf = "qty|group"
        Case "ik": RpRoleOf = "level|group"
        Case "stok": RpRoleOf = "value|entity"
        Case Else: RpRoleOf = "money|group"
    End Select
End Function


' Olcunun deger puani (tarayicidaki rpMeasureScore + rankColumns ile ayni): rol, buyukluk; baslik en cok +3
Public Function RpMeasureScore(ByVal c As Long) As Double
    Dim s As Double, k As Long, bigger As Long
    If RpReady() Then
        If c = oMain Then
            s = s + 40
        ElseIf c = oVal Then
            s = s + 30
        ElseIf c = oQty Then
            s = s + 20
        End If
        If RpIsRef(c) Then s = s - 15
        If OzRate(c) Then s = s - 5
        For k = 1 To mPN
            If mPKind(k) = K_NUM And mPUniq(k) > 1 And k <> c Then
                If Abs(oSt(k, 2)) > Abs(oSt(c, 2)) Then bigger = bigger + 1
            End If
        Next k
        If bigger < 4 Then s = s + 8 - bigger * 2
        If SumRank(mPNames(c)) > 0 Then s = s + 3
        If mPSum(c) Then s = s + 2
    Else
        s = SumRank(mPNames(c)) + IIf(mPSum(c), 5, 0)
    End If
    RpMeasureScore = s
End Function


' Kirilimlari tarayicidaki rankColumns gibi siralar: ana olcuyu aciklama gucu (8,6,4,2) + az degerli olma
Private Sub RpDimOrder(ByRef ord() As Long, ByRef m As Long)
    Dim c As Long, k As Long, i As Long, j As Long, t As Long, sc() As Double, x As Double
    ReDim ord(1 To mPN)
    ReDim sc(1 To mPN)
    For c = 1 To mPN
        If mPKind(c) = K_CAT And mPUniq(c) >= 2 Then
            m = m + 1
            ord(m) = c
            x = 0
            For k = 1 To oND
                If oDims(k) = c Then x = 8 - (k - 1) * 2
            Next k
            If mPUniq(c) <= 8 Then
                x = x + 10
            ElseIf mPUniq(c) <= 20 Then
                x = x + 6
            ElseIf mPUniq(c) <= 50 Then
                x = x + 2
            Else
                x = x - 10
            End If
            sc(m) = x
        End If
    Next c
    For i = 1 To m - 1
        For j = i + 1 To m
            If sc(j) > sc(i) Then
                t = ord(i): ord(i) = ord(j): ord(j) = t
                x = sc(i): sc(i) = sc(j): sc(j) = x
            End If
        Next j
    Next i
End Sub


' ---------- Rapor bicimindeki sayfayi duz tabloya cevirme ----------
' Kurallar tarayicidaki html/src/tidy.js ile aynidir; birini degistirince otekini de degistir.
' Iki satir baslik, birlestirilmis hucre, bos birakilan tekrarlar ve yan yana donemler. Kullanicinin sayfasina dokunulmaz:
' sonuc "<sayfa> (duz)" adli yeni sayfaya yazilir.

Private Function DzBlank(ByVal v As Variant) As Boolean
    If IsError(v) Then
        DzBlank = True
    ElseIf IsEmpty(v) Then
        DzBlank = True
    ElseIf VarType(v) = vbString Then
        DzBlank = (Len(Trim$(CStr(v))) = 0)
    End If
End Function


Private Function DzNum(ByVal v As Variant) As Boolean
    Select Case VarType(v)
        Case vbDouble, vbInteger, vbLong, vbSingle, vbCurrency, vbDecimal: DzNum = True
    End Select
End Function


' Sozcuklere ayrilmis sade metin: " ocak 2026 satis "
Private Function DzWords(ByVal s As String) As String
    Dim i As Long, ch As String, o As String, f As String
    f = Fold(s)
    For i = 1 To Len(f)
        ch = Mid$(f, i, 1)
        If (ch >= "a" And ch <= "z") Or (ch >= "0" And ch <= "9") Then o = o & ch Else o = o & " "
    Next i
    Do While InStr(o, "  ") > 0
        o = Replace(o, "  ", " ")
    Loop
    DzWords = " " & Trim$(o) & " "
End Function


Private Function DzMonth(ByVal w As String) As Long
    Dim a As Variant, b As Variant, i As Long
    a = Array("ocak", "subat", "mart", "nisan", "mayis", "haziran", "temmuz", "agustos", "eylul", "ekim", "kasim", "aralik")
    b = Array("january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december")
    For i = 0 To 11
        If w = a(i) Or w = Left$(a(i), 3) Or w = b(i) Or w = Left$(b(i), 3) Then
            DzMonth = i + 1
            Exit Function
        End If
    Next i
End Function


Private Function DzDigits(ByVal s As String) As Boolean
    Dim i As Long
    If Len(s) = 0 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) < "0" Or Mid$(s, i, 1) > "9" Then Exit Function
    Next i
    DzDigits = True
End Function


' Basliktaki donem. kd: 1 ay, 2 tarih, 3 ceyrek, 4 yil; 0 donem degil. yr = 0: yil yazmiyor
Private Function DzPeriod(ByVal v As Variant, ByRef yr As Long, ByRef mo As Long, ByRef dy As Long, ByRef rest As String) As Long
    Dim s As String, w As Variant, i As Long, f As String, q As Long, nR As Long, p As String
    yr = 0
    mo = 0
    dy = 1
    rest = ""
    If DzBlank(v) Then Exit Function
    If VarType(v) = vbDate Then
        If CDbl(v) < 366 Then Exit Function
        yr = Year(v)
        mo = Month(v)
        dy = Day(v)
        DzPeriod = IIf(dy = 1, 1, 2)
        Exit Function
    End If
    s = Trim$(CStr(v))
    p = Replace(Replace(s, "/", "."), "-", ".")
    w = Split(p, ".")
    If UBound(w) = 1 Then
        If DzDigits(w(0)) And DzDigits(w(1)) And Len(p) <= 7 Then
            If Len(w(1)) = 4 And CLng(w(0)) >= 1 And CLng(w(0)) <= 12 Then
                yr = CLng(w(1))
                mo = CLng(w(0))
            ElseIf Len(w(0)) = 4 And CLng(w(1)) >= 1 And CLng(w(1)) <= 12 Then
                yr = CLng(w(0))
                mo = CLng(w(1))
            End If
            If yr >= 1990 And yr <= 2100 Then DzPeriod = 1
            Exit Function
        End If
    ElseIf UBound(w) = 2 Then
        If DzDigits(w(0)) And DzDigits(w(1)) And DzDigits(w(2)) And Len(p) <= 10 Then
            If Len(w(2)) = 4 Then
                dy = CLng(w(0))
                yr = CLng(w(2))
            ElseIf Len(w(0)) = 4 Then
                dy = CLng(w(2))
                yr = CLng(w(0))
            Else
                Exit Function
            End If
            mo = CLng(w(1))
            If mo >= 1 And mo <= 12 And dy >= 1 And dy <= 31 Then DzPeriod = IIf(dy = 1 And Len(w(0)) = 4, 1, 2)
            Exit Function
        End If
    End If
    p = s
    For i = 1 To Len("_-/.,'()")
        p = Replace(p, Mid$("_-/.,'()", i, 1), " ")
    Next i
    w = Split(CleanSpaces(p), " ")
    i = 0
    Do While i <= UBound(w)
        f = Fold(CStr(w(i)))
        If Len(f) = 0 Then
        ElseIf mo = 0 And q = 0 And DzMonth(f) > 0 Then
            mo = DzMonth(f)
            If yr = 0 And i < UBound(w) Then
                If Len(w(i + 1)) = 2 And DzDigits(w(i + 1)) Then
                    yr = 2000 + CLng(w(i + 1))
                    i = i + 1
                End If
            End If
        ElseIf yr = 0 And Len(f) = 4 And DzDigits(f) And (Left$(f, 2) = "19" Or Left$(f, 2) = "20") Then
            yr = CLng(f)
        ElseIf q = 0 And mo = 0 And Len(f) = 2 And (Left$(f, 1) = "c" Or Left$(f, 1) = "q") And InStr("1234", Right$(f, 1)) > 0 Then
            q = CLng(Right$(f, 1))
        Else
            If Len(rest) > 0 Then rest = rest & " "
            rest = rest & w(i)
            nR = nR + 1
        End If
        i = i + 1
    Loop
    If mo > 0 Then
        DzPeriod = 1
    ElseIf q > 0 Then
        mo = (q - 1) * 3 + 1
        DzPeriod = 3
    ElseIf yr > 0 And nR <= 1 Then
        mo = 1
        DzPeriod = 4
    End If
End Function


Private Function DzTextCell(ByVal v As Variant) As Boolean
    Dim i As Long, s As String
    If VarType(v) <> vbString Then Exit Function
    s = Trim$(CStr(v))
    If IsDate(s) And DzDigits(Replace(Replace(Replace(s, ".", ""), "/", ""), "-", "")) Then Exit Function
    For i = 1 To Len(s)
        If InStr("0123456789.,%$()- ", Mid$(s, i, 1)) = 0 And AscW(Mid$(s, i, 1)) <> 8378 And AscW(Mid$(s, i, 1)) <> 8364 Then
            DzTextCell = True
            Exit Function
        End If
    Next i
End Function


' Bir satirin baslik olabilirligi: metinlerin cogunlugu ya da artan yil/tarih dizisi
Private Function DzHeadRow(ByRef a As Variant, ByVal r As Long, ByVal nC As Long, ByVal widest As Long) As Boolean
    Dim c As Long, fill As Long, tx As Long, ys As Long, ds As Long, oth As Long, last As Double, inc As Boolean, v As Variant
    inc = True
    last = -1
    For c = 1 To nC
        v = a(r, c)
        If Not DzBlank(v) Then
            fill = fill + 1
            If DzTextCell(v) Then
                tx = tx + 1
            ElseIf DzNum(v) Then
                If v = Int(v) And v >= 1990 And v <= 2100 Then ys = ys + 1 Else oth = oth + 1
                If v <= last Then inc = False
                last = v
            ElseIf VarType(v) = vbDate Then
                ds = ds + 1
                If CDbl(v) <= last Then inc = False
                last = CDbl(v)
            End If
        End If
    Next c
    If fill < 1 Or fill < widest * 0.6 Then Exit Function
    If tx >= fill * 0.7 Then
        DzHeadRow = True
    ElseIf tx > 0 And inc And oth = 0 Then
        DzHeadRow = ((ys >= 2 And ds = 0) Or (ds >= 3 And ys = 0))
    End If
End Function


' Hucre metni: tarih basligi da ada girebilsin
Private Function DzTxt(ByVal v As Variant) As String
    If DzBlank(v) Then Exit Function
    If VarType(v) = vbDate Then DzTxt = Format$(v, "yyyy-mm-dd") Else DzTxt = CleanSpaces(CStr(v))
End Function


' Iki satirli baslik: hd dizisine birlesik adlari yazar
Private Function DzJoin(ByRef a As Variant, ByVal t As Long, ByVal b As Long, ByVal nC As Long, ByRef hd() As Variant) As Boolean
    Dim c As Long, nt As Long, nb As Long, span As Long, grp() As Long, nG As Long, keyCol As Boolean, w As Long, okW As Boolean, wide As Long, g As String, tt As String, ss As String, y As Long, m As Long, d As Long, rs As String
    ReDim grp(1 To nC)
    For c = 1 To nC
        If Not DzBlank(a(t, c)) Then nt = nt + 1
        If Not DzBlank(a(b, c)) Then nb = nb + 1
    Next c
    If nt < 2 Or nb < 2 Then Exit Function
    For c = 1 To nC
        If DzNum(a(b, c)) Then
            If DzPeriod(a(b, c), y, m, d, rs) = 0 Then Exit Function
        End If
        If DzBlank(a(t, c)) And Not DzBlank(a(b, c)) Then span = span + 1
        If DzBlank(a(t, c)) Then
            If nG > 0 And Not DzBlank(a(b, c)) Then grp(nG) = grp(nG) + 1
        ElseIf DzBlank(a(b, c)) Then
            keyCol = True
        ElseIf Fold(DzTxt(a(t, c))) = Fold(DzTxt(a(b, c))) Then
            keyCol = True
        Else
            nG = nG + 1
            grp(nG) = 1
        End If
    Next c
    If span < 1 Then Exit Function
    okW = True
    For c = 1 To nG
        If grp(c) > 1 Then
            wide = wide + 1
            If w = 0 Then w = grp(c)
            If grp(c) <> w Then okW = False
        End If
    Next c
    If wide = 0 Then Exit Function
    If Not keyCol And Not (wide >= 2 And okW) Then Exit Function
    ReDim hd(1 To nC)
    For c = 1 To nC
        tt = DzTxt(a(t, c))
        ss = DzTxt(a(b, c))
        If Len(tt) > 0 Then g = tt
        If Len(ss) = 0 Then
            hd(c) = tt
        ElseIf Len(g) = 0 Or Fold(g) = Fold(ss) Then
            hd(c) = ss
        Else
            hd(c) = g & " " & ss
        End If
    Next c
    DzJoin = True
End Function


Private Function DzTotal(ByVal v As Variant) As Boolean
    Dim f As String
    If VarType(v) <> vbString Then Exit Function
    f = Fold(CStr(v))
    DzTotal = OzIsTotal(v) Or Right$(f, 7) = " toplam" Or Right$(f, 8) = " toplami" Or Right$(f, 6) = " total"
End Function


' Etkin sayfa rapor bicimindeyse duz tablo sayfasi onerir. Donen deger: ozet kurmaya devam edilsin mi
Public Function OzDuz() As Boolean
    Dim ws As Object, ur As Object, a As Variant, nR As Long, nC As Long, r As Long, c As Long, n As Long, mrg As Boolean, nMrg As Long, cel As Object, ma As Object
    Dim map() As Long, h As Long, widest As Long, fl As Long, hd() As Variant, joined As Boolean, first As Long, above As String, b As Variant, i As Long, k As Long
    Dim kd() As Long, py() As Long, pm() As Long, pd() As Long, rs() As String, cnt(1 To 4) As Long, kn As Long, y As Long, m As Long, d As Long, s As String
    Dim nOut As Long, msg As String, why As String, outA As Variant, oC As Long, nm As String
    OzDuz = True
    Set ws = ActiveSheet
    If TypeName(ws) <> "Worksheet" Then Exit Function
    If InStr(ws.Name, T2(TX(" (d\u00FCz)"), " (tidy)")) > 0 Or OzIsSheet(ws) Or Left$(ws.Name, 5) = "Panom" Then Exit Function
    Set ur = ws.UsedRange
    nR = ur.Rows.Count
    nC = ur.Columns.Count
    If nR < 3 Or nC < 2 Or nC > 400 Or CDbl(nR) * nC > 3000000# Then Exit Function
    a = ur.Value
    ' Birlestirilmis hucre: metin alttaki satirlara da yazilir (sayi yayilmaz, yoksa toplam katlanir)
    On Error Resume Next
    mrg = True
    mrg = Not (ur.MergeCells = False)
    If Err.Number <> 0 Then mrg = True
    Err.Clear
    On Error GoTo 0
    If mrg And CDbl(nR) * nC <= 60000# Then
        For r = 2 To nR
            For c = 1 To nC
                If DzBlank(a(r, c)) Then
                    Set cel = ur.Cells(r, c)
                    If cel.MergeCells Then
                        Set ma = cel.MergeArea
                        If ma.Rows.Count > 1 And ma.Column = cel.Column And ma.Row < cel.Row Then
                            If VarType(ma.Cells(1, 1).Value) = vbString Then
                                a(r, c) = ma.Cells(1, 1).Value
                                nMrg = nMrg + 1
                            End If
                        End If
                    End If
                End If
            Next c
        Next r
    End If
    ' Bos satirlar atlanir
    ReDim map(1 To nR)
    For r = 1 To nR
        fl = 0
        For c = 1 To nC
            If Not DzBlank(a(r, c)) Then fl = fl + 1
        Next c
        If fl > 0 Then
            n = n + 1
            map(n) = r
            If n <= 50 And fl > widest Then widest = fl
        End If
    Next r
    If n < 3 Then Exit Function
    For i = 1 To IIf(n < 15, n, 15)
        If DzHeadRow(a, map(i), nC, widest) Then
            h = i
            Exit For
        End If
    Next i
    If h = 0 Then Exit Function
    If h > 1 Then joined = DzJoin(a, map(h - 1), map(h), nC, hd)
    first = h
    If joined Then
        first = h - 1
    ElseIf h < n Then
        joined = DzJoin(a, map(h), map(h + 1), nC, hd)
        If joined Then h = h + 1
    End If
    For i = 1 To first - 1
        For c = 1 To nC
            above = above & " " & DzTxt(a(map(i), c))
        Next c
    Next i
    above = above & " " & ws.Name & " " & ws.Parent.Name
    If Not joined Then
        ReDim hd(1 To nC)
        For c = 1 To nC
            hd(c) = DzTxt(a(map(h), c))
        Next c
    End If
    If n - h < 1 Then Exit Function
    ' Govde
    ReDim b(1 To n - h, 1 To nC)
    For i = h + 1 To n
        For c = 1 To nC
            b(i - h, c) = a(map(i), c)
        Next c
    Next i
    nR = n - h
    k = DzOutline(b, nR, nC)
    For c = 1 To nC
        If Len(hd(c)) = 0 Then
            For r = 1 To nR
                If Not DzBlank(b(r, c)) Then
                    hd(c) = TX("S\u00FCtun ") & c
                    Exit For
                End If
            Next r
        End If
    Next c
    ' Donem sutunlari
    ReDim kd(1 To nC)
    ReDim py(1 To nC)
    ReDim pm(1 To nC)
    ReDim pd(1 To nC)
    ReDim rs(1 To nC)
    For c = 1 To nC
        If Not joined And VarType(a(map(h), c)) = vbDate Then kd(c) = DzPeriod(a(map(h), c), y, m, d, s) Else kd(c) = DzPeriod(hd(c), y, m, d, s)
        py(c) = y
        pm(c) = m
        pd(c) = d
        rs(c) = s
        If kd(c) > 0 Then cnt(kd(c)) = cnt(kd(c)) + 1
    Next c
    kn = 1
    For i = 2 To 4
        If cnt(i) > cnt(kn) Then kn = i
    Next i
    If cnt(kn) > 0 Then nOut = DzWide(b, nR, nC, hd, kd, py, pm, pd, rs, kn, above, outA, oC, why)
    If nOut = 0 Then
        If Not joined And nMrg = 0 And k = 0 Then Exit Function
        nOut = DzPlain(b, nR, nC, hd, outA, oC)
    End If
    If joined Then why = T2(TX("iki sat\u0131rl\u0131 ba\u015Fl\u0131k birle\u015Ftirilecek"), "the two-row heading will be joined") & IIf(Len(why) > 0, "; ", "") & why
    If nMrg + k > 0 Then why = why & IIf(Len(why) > 0, "; ", "") & T2(TX("birle\u015Ftirilmi\u015F ya da bo\u015F b\u0131rak\u0131lan ") & (nMrg + k) & TX(" h\u00FCcre doldurulacak"), (nMrg + k) & " merged or blank cells will be filled")
    msg = T2(TX("Bu sayfa rapor bi\u00E7iminde: ") & why & "." & vbCrLf & vbCrLf & TX("\u00D6zet do\u011Fru \u00E7\u0131ks\u0131n diye yeni bir sayfada d\u00FCz tablo kurulsun mu? Senin sayfana dokunulmaz."), "This sheet is laid out as a report: " & why & "." & vbCrLf & vbCrLf & "Build a plain table on a new sheet so the summary is right? Your sheet is not touched.")
    If Not AskYesUI(msg) Then Exit Function
    nm = DzSheetName(ws.Parent, ws.Name, T2(TX(" (d\u00FCz)"), " (tidy)"))
    Set cel = ws.Parent.Worksheets.Add(After:=ws)
    cel.Name = nm
    cel.Range(cel.Cells(1, 1), cel.Cells(nOut, oC)).Value = outA
    For c = 1 To oC
        If nOut > 1 Then
            If VarType(outA(2, c)) = vbDate Then cel.Range(cel.Cells(2, c), cel.Cells(nOut, c)).NumberFormat = OzDF()
        End If
    Next c
    cel.Range(cel.Cells(1, 1), cel.Cells(1, oC)).Font.Bold = True
    cel.Activate
    cel.Range("A2").Select
End Function


Private Function DzSheetName(ByVal wb As Object, ByVal nm As String, ByVal suf As String) As String
    Dim k As Long, t As String, ws As Object
    k = 1
    Do
        t = Left$(nm, 27 - Len(suf)) & suf
        If k > 1 Then t = t & " " & k
        Set ws = Nothing
        On Error Resume Next
        Set ws = wb.Worksheets(t)
        Err.Clear
        On Error GoTo 0
        If ws Is Nothing Then Exit Do
        k = k + 1
    Loop
    DzSheetName = t
End Function


' Ilk sutunlarda yalniz grubun ilk satirinda yazan deger alta yayilir; doldurulan hucre sayisi doner
Private Function DzOutline(ByRef b As Variant, ByVal nR As Long, ByVal nC As Long) As Long
    Dim c As Long, r As Long, bl As Long, rt As Long, ok As Boolean, seen As Object, par As String, f As String, last As Variant
    If nR < 4 Then Exit Function
    For c = 1 To IIf(nC - 1 < 3, nC - 1, 3)
        If DzBlank(b(1, c)) Then Exit For
        bl = 0
        rt = 0
        ok = True
        par = ""
        Set seen = NewSet()
        For r = 1 To nR
            If c > 1 Then
                If Not DzBlank(b(r, c - 1)) Then
                    If CStr(b(r, c - 1)) <> par Then
                        par = CStr(b(r, c - 1))
                        Set seen = NewSet()
                    End If
                End If
            End If
            If DzBlank(b(r, c)) Then
                bl = bl + 1
                If Not DzBlank(b(r, c + 1)) Then rt = rt + 1
            ElseIf VarType(b(r, c)) <> vbString Then
                ok = False
            Else
                f = Fold(CStr(b(r, c)))
                If IndexGet(seen, f) > 0 Then ok = False Else IndexPut seen, f, 1
            End If
            If Not ok Then Exit For
        Next r
        If Not ok Or bl < nR * 0.45 Or rt < bl * 0.95 Or bl = 0 Then Exit For
        last = Empty
        For r = 1 To nR
            If Not DzBlank(b(r, c)) Then
                last = b(r, c)
            ElseIf Not IsEmpty(last) Then
                If Not DzTotal(last) Then
                    b(r, c) = last
                    DzOutline = DzOutline + 1
                End If
            End If
        Next r
    Next c
End Function


' Yalniz basligi ve bosluklari duzelen tablo
Private Function DzPlain(ByRef b As Variant, ByVal nR As Long, ByVal nC As Long, ByRef hd() As Variant, ByRef outA As Variant, ByRef oC As Long) As Long
    Dim r As Long, c As Long, n As Long, k As Long, kn As Object
    Set kn = NewSet()
    DzKnown b, nR, nC, kn
    For c = 1 To nC
        If Len(hd(c)) > 0 Then oC = oC + 1
    Next c
    ReDim outA(1 To nR + 1, 1 To oC)
    n = 1
    For r = 0 To nR
        If r > 0 Then
            If DzSub(b, r, nC, kn) Then GoTo Nx
            n = n + 1
        End If
        k = 0
        For c = 1 To nC
            If Len(hd(c)) > 0 Then
                k = k + 1
                If r = 0 Then outA(1, k) = hd(c) Else outA(n, k) = b(r, c)
            End If
        Next c
Nx:
    Next r
    DzPlain = n
End Function


' Alt toplam satiri: "Toplam", "Genel Toplam" ya da onundeki ad tabloda deger olarak gecen "Marmara Toplami"
Private Sub DzKnown(ByRef b As Variant, ByVal nR As Long, ByVal nC As Long, ByVal kn As Object)
    Dim r As Long, c As Long, f As String
    For r = 1 To nR
        For c = 1 To IIf(nC < 4, nC, 4)
            If VarType(b(r, c)) = vbString Then
                f = Fold(CStr(b(r, c)))
                If Len(f) > 0 Then
                    If IndexGet(kn, f) = 0 Then IndexPut kn, f, 1
                End If
            End If
        Next c
    Next r
End Sub

Private Function DzSub(ByRef b As Variant, ByVal r As Long, ByVal nC As Long, ByVal kn As Object) As Boolean
    Dim c As Long, f As String, g As String, k As Long
    For c = 1 To nC
        If VarType(b(r, c)) = vbString And k < 3 Then
            If Len(Trim$(CStr(b(r, c)))) > 0 Then
                k = k + 1
                f = Fold(CStr(b(r, c)))
                g = f
                If OzIsTotal(b(r, c)) Then
                    DzSub = True
                    Exit Function
                End If
                If Right$(f, 7) = " toplam" Then g = Left$(f, Len(f) - 7)
                If Right$(f, 8) = " toplami" Then g = Left$(f, Len(f) - 8)
                If Right$(f, 6) = " total" Then g = Left$(f, Len(f) - 6)
                If g <> f Then
                    If IndexGet(kn, g) > 0 Then
                        DzSub = True
                        Exit Function
                    End If
                End If
            End If
        End If
    Next c
End Function


' Yan yana donemler: her donem ayri satir. Uygun degilse 0
Private Function DzWide(ByRef b As Variant, ByVal nR As Long, ByVal nC As Long, ByRef hd() As Variant, ByRef kd() As Long, ByRef py() As Long, ByRef pm() As Long, ByRef pd() As Long, ByRef rs() As String, ByVal kn As Long, ByVal above As String, ByRef outA As Variant, ByRef oC As Long, ByRef why As String) As Long
    Dim c As Long, r As Long, i As Long, j As Long, nn As Long, nu As Long, use() As Boolean, yr As Long, guess As Boolean, w As Variant, need As Boolean
    Dim per() As Double, nP As Long, x As Double, meas() As String, nM As Long, at() As Long, cntM As Long, keep() As Boolean, drop As String, a As Long, t As String, live As Boolean, cut As Long
    Dim known As Object, n As Long, k As Long, hit As Boolean, nKeep As Long, dn As String, lastM As Long, add As Long, mw As Variant
    ReDim use(1 To nC)
    ReDim keep(1 To nC)
    For c = 1 To nC
        use(c) = (kd(c) = kn Or (kn = 1 And kd(c) = 2))
        If use(c) Then
            If py(c) = 0 Then need = True
            For r = 1 To IIf(nR < 500, nR, 500)
                If Not DzBlank(b(r, c)) Then
                    nn = nn + 1
                    If DzNum(b(r, c)) Then nu = nu + 1
                End If
            Next r
        End If
    Next c
    If nn = 0 Then Exit Function
    If nu / nn < 0.8 Then Exit Function
    ' Yil yazmiyorsa ust satirlardan, sayfa ya da dosya adindan
    If need Then
        For Each w In Split(DzWords(above), " ")
            If Len(w) = 4 And Left$(w, 2) = "20" And DzDigits(CStr(w)) Then
                If CLng(w) > yr Then yr = CLng(w)
            End If
        Next w
        If yr = 0 Then
            yr = Year(Date)
            guess = True
        End If
    End If
    ' Olculer
    ReDim meas(1 To 8)
    ReDim at(1 To 8, 1 To nC)
    For c = 1 To nC
        If use(c) Then
            k = 0
            For i = 1 To nM
                If Fold(meas(i)) = Fold(rs(c)) Then k = i
            Next i
            If k = 0 Then
                nM = nM + 1
                If nM > 8 Then Exit Function
                meas(nM) = rs(c)
            End If
        End If
    Next c
    ' Kasim, Aralik, Ocak: yil doner; her olcunun kendi sirasina bakilir
    If need Then
        For i = 1 To nM
            lastM = 0
            add = 0
            For c = 1 To nC
                If use(c) And py(c) = 0 And Fold(rs(c)) = Fold(meas(i)) Then
                    If pm(c) < lastM Then add = add + 1
                    lastM = pm(c)
                End If
            Next c
            lastM = 0
            For c = 1 To nC
                If use(c) And py(c) = 0 And Fold(rs(c)) = Fold(meas(i)) Then
                    If pm(c) < lastM Then add = add - 1
                    lastM = pm(c)
                    py(c) = -(yr - add)
                End If
            Next c
        Next i
        For c = 1 To nC
            py(c) = Abs(py(c))
        Next c
    End If
    ReDim per(1 To nC)
    For c = 1 To nC
        If use(c) Then
            x = CDbl(DateSerial(py(c), pm(c), pd(c)))
            hit = False
            For i = 1 To nP
                If per(i) = x Then hit = True
            Next i
            If Not hit Then
                nP = nP + 1
                per(nP) = x
            End If
        End If
    Next c
    If nP < IIf(kn = 4, 2, 3) Then Exit Function
    QuickSortD per, 1, nP
    For i = 1 To nM
        cntM = 0
        For c = 1 To nC
            If use(c) Then
                If Fold(rs(c)) = Fold(meas(i)) Then
                    x = CDbl(DateSerial(py(c), pm(c), pd(c)))
                    For j = 1 To nP
                        If per(j) = x Then
                            If at(i, j) > 0 Then Exit Function
                            at(i, j) = c
                            cntM = cntM + 1
                        End If
                    Next j
                End If
            End If
        Next c
        If cntM < nP * 0.5 Then Exit Function
    Next i
    For i = 1 To nM
        If Len(meas(i)) = 0 Then
            meas(i) = T2(LX(TX("De\u011Fer")), "Value")
            If nM = 1 Then
                For Each mw In Array(TX("Sat\u0131\u015F"), "Ciro", LX("Adet"), "Miktar", "Gider", "Maliyet", "Stok", TX("\u00DCretim"), "Sevkiyat", "Tutar", TX("B\u00FCt\u00E7e"), "Gelir", TX("K\u00E2r"), "Toplama", TX("Sipari\u015F"), "Sales", "Revenue", "Quantity", "Cost", "Stock", "Output", "Budget")
                    If InStr(DzWords(above), DzWords(CStr(mw))) > 0 Then
                        meas(i) = CStr(mw)
                        Exit For
                    End If
                Next mw
            End If
        End If
    Next i
    ' Satir toplami gibi sayilar her aya tekrar yazilirsa katlanir: alinmaz
    For c = 1 To nC
        If Not use(c) And Len(hd(c)) > 0 Then
            a = 0
            nu = 0
            For r = 1 To IIf(nR < 500, nR, 500)
                If Not DzBlank(b(r, c)) Then
                    a = a + 1
                    If DzNum(b(r, c)) Then nu = nu + 1
                End If
            Next r
            t = DzWords(CStr(hd(c)))
            hit = False
            For Each mw In Array("id", "no", "kod", "kodu", "code", "numara", "numarasi", "sku", "barkod", "barcode", "yil", "ay", "hafta", "gun", "donem", "sinif")
                If InStr(t, " " & mw & " ") > 0 Then hit = True
            Next mw
            If a > 0 Then
                If nu / a >= 0.8 And Not hit Then
                    drop = drop & IIf(Len(drop) > 0, ", ", "") & hd(c)
                Else
                    keep(c) = True
                    nKeep = nKeep + 1
                End If
            End If
        End If
    Next c
    ' Sondaki bos ya da hep sifir donemler henuz yasanmamis aylardir
    Do While nP > 2
        live = False
        For i = 1 To nM
            c = at(i, nP)
            If c > 0 Then
                For r = 1 To nR
                    If DzNum(b(r, c)) Then
                        If b(r, c) <> 0 Then live = True
                    End If
                Next r
            End If
        Next i
        If live Then Exit Do
        nP = nP - 1
        cut = cut + 1
    Loop
    If CDbl(nR) * nP > 900000# Then Exit Function
    Set known = NewSet()
    DzKnown b, nR, nC, known
    oC = nKeep + 1 + nM
    ReDim outA(1 To nR * nP + 1, 1 To oC)
    k = 0
    For c = 1 To nC
        If keep(c) Then
            k = k + 1
            outA(1, k) = hd(c)
        End If
    Next c
    dn = T2(TX("D\u00F6nem"), "Period")
    outA(1, nKeep + 1) = dn
    For i = 1 To nM
        outA(1, nKeep + 1 + i) = meas(i)
    Next i
    n = 1
    For r = 1 To nR
        If Not DzSub(b, r, nC, known) Then
            For j = 1 To nP
                hit = False
                For i = 1 To nM
                    If at(i, j) > 0 Then
                        If Not DzBlank(b(r, at(i, j))) Then hit = True
                    End If
                Next i
                If hit Then
                    n = n + 1
                    k = 0
                    For c = 1 To nC
                        If keep(c) Then
                            k = k + 1
                            outA(n, k) = b(r, c)
                        End If
                    Next c
                    outA(n, nKeep + 1) = CDate(per(j))
                    For i = 1 To nM
                        If at(i, j) > 0 Then outA(n, nKeep + 1 + i) = b(r, at(i, j))
                    Next i
                End If
            Next j
        End If
    Next r
    If n < 2 Then Exit Function
    why = T2("yan yana duran " & (nP + cut) & TX(" d\u00F6nem sat\u0131rlara \u00E7evrilecek"), (nP + cut) & " side-by-side periods will become rows")
    If guess Then why = why & T2(TX(" (y\u0131l yazm\u0131yor, ") & yr & TX(" say\u0131lacak)"), " (no year given, " & yr & " assumed)")
    If Len(drop) > 0 Then why = why & T2(TX("; iki kez say\u0131lmamas\u0131 i\u00E7in al\u0131nmayacak s\u00FCtun: ") & drop, "; left out to avoid double counting: " & drop)
    DzWide = n
End Function

Public Function OtoEN() As Boolean
    Dim s As String, id As Long
    If mLang = 0 Then
        mLang = 1
        On Error Resume Next
        s = LCase$(Environ$("OTOPANO_LANG"))
        If s <> "en" And s <> "tr" Then s = GetSetting("Otopano", "Ayar", "Dil", "")
        If s = "en" Then
            mLang = 2
        ElseIf s <> "tr" Then
            id = 0
            id = Application.LanguageSettings.LanguageID(2)
            If id <> 0 And id <> 1055 Then mLang = 2
        End If
        Err.Clear
        On Error GoTo 0
    End If
    OtoEN = (mLang = 2)
End Function


' Sinama ve elle secim icin: "tr" veya "en"
Public Sub OtoSetLang(ByVal l As String)
    If LCase$(l) = "en" Then mLang = 2 Else mLang = 1
End Sub


Public Sub LxNew()
    Set mLx = New Collection
End Sub


' Koleksiyon anahtarlari buyuk/kucuk harf ayirmaz: ayni anahtarda ~ eklenerek ayrilir
Public Sub LxAdd(ByVal a As String, ByVal b As String)
    Dim k As String, v As String
    k = a
    On Error Resume Next
    Do
        Err.Clear
        v = mLx.Item(k)
        If Err.Number <> 0 Then Exit Do
        k = k & "~"
    Loop
    Err.Clear
    mLx.Add a & ChrW$(1) & b, k
    On Error GoTo 0
End Sub


Private Function LxFind(ByVal s As String, ByRef r As String) As Boolean
    Dim k As String, v As String, n As Long, p As Long
    If Len(s) = 0 Then Exit Function
    k = s
    On Error Resume Next
    Do While n < 8
        Err.Clear
        v = ""
        v = mLx.Item(k)
        If Err.Number <> 0 Then Exit Do
        p = InStr(v, ChrW$(1))
        If p > 0 Then
            If StrComp(Left$(v, p - 1), s, vbBinaryCompare) = 0 Then
                r = Mid$(v, p + 1)
                LxFind = True
                Exit Do
            End If
        End If
        k = k & "~"
        n = n + 1
    Loop
    Err.Clear
    On Error GoTo 0
End Function


Public Function LX(ByVal s As String) As String
    Dim t As String, r As String, a As Long, b As Long
    LX = s
    If Not OtoEN() Then Exit Function
    If mLx Is Nothing Then LxBuild
    If LxFind(s, r) Then
        LX = r
        Exit Function
    End If
    t = Trim$(s)
    If Len(t) = 0 Or t = s Then Exit Function
    If LxFind(t, r) Then
        a = InStr(s, t)
        LX = Left$(s, a - 1) & r & Mid$(s, a + Len(t))
    End If
End Function


' Iki dilli kisa metin: kaynakta yerinde yazilir
Public Function T2(ByVal tr As String, ByVal en As String) As String
    If OtoEN() Then T2 = en Else T2 = tr
End Function


' Komut listesindeki "Kod|Etiket" Ingilizcede "Kod|English|Turkce" olur; arama iki dilde de bulur
Public Function LxItem(ByVal it As String) As String
    Dim p As Long, lab As String, en As String
    LxItem = it
    If Not OtoEN() Then Exit Function
    p = InStr(it, "|")
    If p = 0 Then Exit Function
    lab = Mid$(it, p + 1)
    en = LX(lab)
    If en <> lab Then LxItem = Left$(it, p) & en & "|" & lab
End Function


Public Function LxMonths() As Variant
    If OtoEN() Then
        LxMonths = Array("January", "February", "March", "April", "May", "June", "July", "August", "September", "October", "November", "December")
    Else
        LxMonths = Array("Ocak", TX("\u015Eubat"), "Mart", "Nisan", TX("May\u0131s"), "Haziran", "Temmuz", TX("A\u011Fustos"), TX("Eyl\u00FCl"), "Ekim", TX("Kas\u0131m"), TX("Aral\u0131k"))
    End If
End Function


' ---------- Serit ----------

Public Sub X_Dil()
    Dim msg As String
    If OtoEN() Then
        OtoSetLang "tr"
        msg = TX("Dil T\u00FCrk\u00E7e oldu. \u015Eerit etiketleri hemen, a\u00E7\u0131k men\u00FCler Excel yeniden a\u00E7\u0131l\u0131nca de\u011Fi\u015Fir.")
    Else
        OtoSetLang "en"
        msg = "Language set to English. Ribbon labels change now; other open menus change after Excel restarts."
    End If
    On Error Resume Next
    SaveSetting "Otopano", "Ayar", "Dil", IIf(OtoEN(), "en", "tr")
    If Not mRib Is Nothing Then mRib.Invalidate
    Err.Clear
    On Error GoTo 0
    MsgBox msg, vbInformation, "Otopano"
End Sub


' Uretilmis dosya: i18n/gen_dil.py. Elle degistirme.
Private Sub LxLoad1()
    LxAdd "", ":"
    LxAdd TX("%100 y\u0131\u011F\u0131lm\u0131\u015F alan"), "100% stacked area"
    LxAdd TX("%100 y\u0131\u011F\u0131lm\u0131\u015F s\u00FCtun"), "100% stacked column"
    LxAdd TX("%100 y\u0131\u011F\u0131lm\u0131\u015F \u00E7ubuk"), "100% stacked bar"
    LxAdd TX("'180 g\u00FCnden eski toplam"), "'Total older than 180 days"
    LxAdd TX("'ABC s\u0131n\u0131flar\u0131"), "'ABC classes"
    LxAdd TX("'ABC s\u0131n\u0131flar\u0131 (b\u00FCy\u00FCkl\u00FC\u011Fe g\u00F6re: ilk %80 A, sonraki %15 B, kalan C)"), "'ABC classes (by size: first 80% A, next 15% B, rest C)"
    LxAdd TX("'Bu d\u00F6nem"), "'This period"
    LxAdd TX("'De\u011Fer"), "'Value"
    LxAdd TX("'De\u011Fi\u015Fim"), "'Change"
    LxAdd "'Dikkat edilecekler", "'Things to watch"
    LxAdd "'Durum", "'Status"
    LxAdd TX("'D\u00F6nem"), "'Period"
    LxAdd TX("'D\u00F6nem ba\u015F\u0131"), "'Period start"
    LxAdd "'Etiket", "'Label"
    LxAdd TX("'E\u011Filim"), "'Trend"
    LxAdd TX("'E\u015Fik alt\u0131"), "'Below threshold"
    LxAdd TX("'E\u015Fik alt\u0131 toplam"), "'Total below threshold"
    LxAdd TX("'E\u015Fi\u011Fi a\u015Fan bir durum yok."), "'Nothing crosses a threshold."
    LxAdd "'Fark", "'Difference"
    LxAdd TX("'Ge\u00E7en y\u0131l ayn\u0131 d\u00F6nem"), "'Same period last year"
    LxAdd TX("'G\u00FCn say\u0131m\u0131 i\u00E7in tarih"), "'Date for day count"
    LxAdd "'Hesap", "'Calc"
    LxAdd TX("'Kalem detay\u0131: i\u015Faretli kalemler \u00F6nce (ilk 30)"), "'Item detail: flagged items first (top 30)"
    LxAdd TX("'Kay\u0131t"), "'Records"
    LxAdd TX("'K\u0131yas"), "'Comparison"
    LxAdd TX("'K\u0131yas d\u00F6nemi"), "'Comparison period"
    LxAdd TX("'Ne de\u011Fi\u015Fti? Bu d\u00F6nem ile k\u0131yas d\u00F6nemi aras\u0131ndaki fark"), "'What changed? Difference between this period and the comparison period"
    LxAdd "'Neden", "'Why"
    LxAdd "'Oran", "'Ratio"
    LxAdd "'Pay", "'Share"
    LxAdd TX("'Program bu veriyi \u015F\u00F6yle okudu:"), "'This is how the program read the data:"
    LxAdd TX("'Program\u0131n \u00F6nerisi sar\u0131 h\u00FCcrelerde. Yanl\u0131\u015F olan\u0131 listeden de\u011Fi\u015Ftir, sonra \u015Feritte Otopano > \u00D6zet > \u015Eablondan kur d\u00FC\u011Fmesine yeniden bas. * zorunlu."), "'The program's suggestion is in the yellow cells. Change any wrong one from the list, then press Otopano > Summary > Build from template on the ribbon again. * required."
    LxAdd "'Rapor tarihi", "'Report date"
    LxAdd TX("'Sar\u0131 h\u00FCcrelere ba\u015Fka bir tarih yazarsan kartlar, c\u00FCmle ve tablolar o d\u00F6neme g\u00F6re yeniden hesaplan\u0131r."), "'Type another date in the yellow cells and the cards, sentence and tables recalculate for that period."
    LxAdd TX("'Sar\u0131 h\u00FCcreleri de\u011Fi\u015Ftirirsen kartlar ve c\u00FCmle yeniden hesaplan\u0131r. Dikkat listesi, ABC ve kalem listesi komut yeniden \u00E7al\u0131\u015Ft\u0131r\u0131l\u0131nca g\u00FCncellenir."), "'Change the yellow cells and the cards and sentence recalculate. The watch list, ABC and item list update when the command runs again."
    LxAdd TX("'Sat\u0131r (kalem)"), "'Row (item)"
    LxAdd TX("'S\u00FCtun"), "'Column"
    LxAdd TX("'S\u00FCtunlar\u0131 e\u015Fle\u015Ftir:"), "'Map the columns:"
    LxAdd TX("'S\u00FCzge\u00E7ler: sar\u0131 listeden se\u00E7ince kartlar, c\u00FCmle, grafikler ve tablolar o se\u00E7ime g\u00F6re hesaplan\u0131r."), "'Filters: pick from the yellow lists and the cards, sentence, charts and tables follow that choice."
    LxAdd TX("'S\u0131n\u0131f"), "'Class"
    LxAdd "'Tarih", "'Date"
    LxAdd TX("'Tarihe g\u00F6re toplam"), "'Total by date"
    LxAdd "'Toplam", "'Total"
    LxAdd "'Yuva", "'Slot"
    LxAdd TX("'Y\u0131lba\u015F\u0131ndan beri"), "'Year to date"
    LxAdd TX("'\u00D6nceki rapor tarihi"), "'Previous report date"
    LxAdd TX("'\u00D6nceki rapor toplam\u0131"), "'Previous report total"
    LxAdd TX("'\u00DCst s\u0131n\u0131r \u00FCst\u00FC"), "'Above upper limit"
    LxAdd TX("'\u0130leri tarih 30 g\u00FCn"), "'Future date within 30 days"
    LxAdd TX("'\u0130leri tarih ge\u00E7mi\u015F"), "'Future date passed"
    LxAdd TX("'\u015Eablon:"), "'Template:"
    LxAdd TX("(T\u00FCm\u00FC)"), "(All)"
    LxAdd TX("(bo\u015F veya barkodda olmayan karakter, T\u00FCrk\u00E7e harf gibi)."), "(empty or characters a barcode cannot hold, such as Turkish letters)."
    LxAdd TX("(bo\u015F)."), "(empty)."
    LxAdd "(kurulamaz:", "(cannot build:"
    LxAdd "(ortalama)", "(average)"
    LxAdd TX("(pay, bu d\u00F6nem)"), "(numerator, this period)"
    LxAdd TX("(pay, k\u0131yas)"), "(numerator, comparison)"
    LxAdd TX("(payda, bu d\u00F6nem)"), "(denominator, this period)"
    LxAdd TX("(payda, k\u0131yas)"), "(denominator, comparison)"
    LxAdd "(temiz)", "(clean)"
    LxAdd TX("(tutuldu, istersen Otopano sayfas\u0131ndan \u00E7\u0131kar)."), "(kept; remove it on the Otopano sheet if you like)."
    LxAdd "(uyum %", "(fit"
    LxAdd "(yok)", "(none)"
    LxAdd TX("(\u00E7\u0131kar\u0131ld\u0131)."), "(removed)."
    LxAdd TX("(\u015Fimdiki)"), "(current)"
    LxAdd TX(", d\u00F6nem baz\u0131nda"), ", by period"
    LxAdd TX(", hatal\u0131:"), ", errors:"
    LxAdd ", ilk", ", first"
    LxAdd ", tekil", ", unique"
    LxAdd TX(", tekrarl\u0131"), ", repeated"
    LxAdd TX(", toplam\u0131"), ", total"
    LxAdd TX("- Bo\u015Fluk veya g\u00F6r\u00FCnmez karakter:"), "- Spaces or invisible characters:"
    LxAdd TX("- Listede ger\u00E7ekten yok:"), "- Really not in the list:"
    LxAdd TX("- Metin olarak kay\u0131tl\u0131 say\u0131:"), "- Number stored as text:"
    LxAdd TX("- Noktalama fark\u0131:"), "- Punctuation difference:"
    LxAdd TX("- Olas\u0131 yaz\u0131m hatas\u0131:"), "- Possible typo:"
    LxAdd TX("- T\u00FCrk\u00E7e karakter veya harf fark\u0131:"), "- Turkish character or letter case difference:"
    LxAdd ".", "/"
    LxAdd ". Kaynak:", ". Source:"
    LxAdd ". Yinelenen:", ". Duplicates:"
    LxAdd TX(". \u00E7eyrek"), "quarter"
    LxAdd "0 = (yok)", "0 = (none)"
    LxAdd TX("0 = Ba\u015Fka bir dosya se\u00E7"), "0 = Choose another file"
    LxAdd TX("0 = Kay\u0131t say\u0131s\u0131"), "0 = Record count"
    LxAdd TX("0 ile 1 aras\u0131na \u00F6l\u00E7ekle"), "Scale between 0 and 1"
    LxAdd TX("1 = Bir s\u00FCtundaki benzersiz de\u011Ferler"), "1 = Unique values in a column"
    LxAdd "1 = Endeks", "1 = Index"
    LxAdd TX("1 = E\u015Fittir"), "1 = Equals"
    LxAdd TX("1 = G\u00FCn"), "1 = Day"
    LxAdd "1 = Otomatik anla", "1 = Detect automatically"
    LxAdd TX("1 = Panonun \u00FCst\u00FCnde d\u00FC\u011Fme olarak"), "1 = As buttons above the dashboard"
    LxAdd TX("1 = Se\u00E7ili alan\u0131n dolgusuna uygula"), "1 = Apply to the fill of the selection"
    LxAdd TX("1 = Tablonun sa\u011F\u0131na, yeni s\u00FCtun"), "1 = To the right of the table, new column"
    LxAdd TX("1 = T\u00FCm grafiklerde"), "1 = On all charts"
    LxAdd TX("1 = T\u00FCm grafiklerde, ayr\u0131nt\u0131l\u0131 (i i\u015Fareti)"), "1 = On all charts, detailed (i icon)"
    LxAdd TX("1 = \u00DCstteki de\u011Ferle"), "1 = With the value above"
    LxAdd TX("1 = \u0130kisi de do\u011Fru olsun (VE)"), "1 = Both must be true (AND)"
    LxAdd TX("1 ile 9 aras\u0131nda bir say\u0131 yaz."), "Type a number between 1 and 9."
    LxAdd TX("1. Dosyalar\u0131 tara"), "1. Scan files"
    LxAdd TX("1. \u00E7eyrek"), "1st quartile"
    LxAdd TX("10 ki\u015Fiden"), "out of 10 people"
    LxAdd TX("12 d\u00F6nem kayan toplam"), "12-period rolling total"
    LxAdd TX("12 d\u00F6nem toplam\u0131"), "12-period total"
    LxAdd TX("180 g\u00FCnden eski"), "older than 180 days"
    LxAdd TX("180 g\u00FCnden eski;"), "older than 180 days;"
    LxAdd "2 = 65 demek %65", "2 = 65 means 65%"
    LxAdd "2 = Ay", "2 = Month"
    LxAdd TX("2 = Ayr\u0131 sayfaya (sayfa ad\u0131: ... hesap)"), "2 = On a separate sheet (named ... hesap)"
    LxAdd TX("2 = Biri do\u011Fru olsun yeter (YADA)"), "2 = One true is enough (OR)"
    LxAdd TX("2 = E\u015Fit de\u011Fil"), "2 = Not equal"
    LxAdd TX("2 = Hi\u00E7birinde"), "2 = On none"
    LxAdd TX("2 = Kendim yazay\u0131m (noktal\u0131 virg\u00FClle ay\u0131r)"), "2 = I will type them (separate with semicolons)"
    LxAdd TX("2 = Se\u00E7ili alan\u0131n yaz\u0131s\u0131na uygula"), "2 = Apply to the font of the selection"
    LxAdd TX("2 = Yaln\u0131z Excel'in de\u011Fer ipucu"), "2 = Only Excel's value tooltip"
    LxAdd TX("2 = Yaln\u0131z men\u00FCde"), "2 = Only in the menu"
    LxAdd TX("2 = Yazaca\u011F\u0131m de\u011Ferle"), "2 = With a value I type"
    LxAdd TX("2 = Y\u0131ll\u0131k % de\u011Fi\u015Fim"), "2 = Yearly % change"
    LxAdd TX("2. Birle\u015Ftir ve pano kur"), "2. Combine and build dashboard"
    LxAdd "3 = 0,65 demek %65", "3 = 0.65 means 65%"
    LxAdd TX("3 = Ayl\u0131k % de\u011Fi\u015Fim"), "3 = Monthly % change"
    LxAdd TX("3 = B\u00FCy\u00FCkt\u00FCr"), "3 = Greater than"
    LxAdd TX("3 = Grafik grafik se\u00E7ece\u011Fim"), "3 = I will choose chart by chart"
    LxAdd TX("3 = Yaln\u0131z kodu g\u00F6ster"), "3 = Only show the code"
    LxAdd TX("3 = Y\u0131l"), "3 = Year"
    LxAdd TX("3 d\u00F6nem ortalamas\u0131"), "3-period average"
    LxAdd TX("3. \u00E7eyrek"), "3rd quartile"
    LxAdd TX("30 g\u00FCn i\u00E7inde"), "within 30 days"
    LxAdd TX("30 g\u00FCn i\u00E7inde;"), "within 30 days;"
    LxAdd TX("4 = B\u00FCy\u00FCk veya e\u015Fit"), "4 = Greater or equal"
    LxAdd TX("4 = Tek oran yazaca\u011F\u0131m"), "4 = I will type a single rate"
    LxAdd TX("5 = K\u00FC\u00E7\u00FCkt\u00FCr"), "5 = Less than"
    LxAdd TX("6 = K\u00FC\u00E7\u00FCk veya e\u015Fit"), "6 = Less or equal"
    LxAdd TX("7 = \u0130\u00E7erir"), "7 = Contains"
    LxAdd TX("8 = Bo\u015F"), "8 = Empty"
    LxAdd "9 = Dolu", "9 = Not empty"
    LxAdd TX(": ay s\u00FCtunundan bir h\u00FCcre se\u00E7."), ": select a cell in the month column."
    LxAdd TX(": s\u00FCz\u00FClecek s\u00FCtundan bir h\u00FCcre se\u00E7."), ": select a cell in the column to filter."
    LxAdd TX(": tarih s\u00FCtunundan bir h\u00FCcre se\u00E7."), ": select a cell in the date column."
    LxAdd TX(": tarih tek s\u00FCtunda m\u0131?"), ": is the date in one column?"
    LxAdd TX(": tutar s\u00FCtunundan bir h\u00FCcre se\u00E7. Ba\u015Fka a\u00E7\u0131k dosya da olabilir."), ": select a cell in the amount column. It can be in another open file."
    LxAdd TX(": u\u00E7 de\u011Fer,"), ": extreme value,"
    LxAdd TX(": yaln\u0131z belirli sat\u0131rlar m\u0131 al\u0131ns\u0131n? \u00D6rnek: T\u00FCr s\u00FCtununda Opex."), ": take only certain rows? Example: Opex in the Type column."
    LxAdd ": yenilenemedi (", ": could not refresh ("
    LxAdd TX(": y\u0131l s\u00FCtunundan bir h\u00FCcre se\u00E7."), ": select a cell in the year column."
    LxAdd TX("ABC (Pareto) s\u0131n\u0131flamas\u0131"), "ABC (Pareto) classification"
    LxAdd "ABC analizi", "ABC analysis"
    LxAdd TX("ABD haritas\u0131"), "US map"
    LxAdd TX("ALTTOPLAM: s\u00FCzgece duyarl\u0131"), "SUBTOTAL: filter-aware"
    LxAdd "AY", "MONTH"
    LxAdd "Adet", "Count"
    LxAdd TX("Adland\u0131r\u0131lm\u0131\u015F aral\u0131klar ve bozuklar"), "Named ranges and broken ones"
    LxAdd "Adlar", "Names"
    LxAdd "Adres", "Address"
    LxAdd "Alan", "Area"
    LxAdd TX("Alan trendi kart\u0131"), "Area trend card"
    LxAdd TX("Alanlar\u0131 yeniden oku"), "Re-read fields"
    LxAdd TX("Almanya haritas\u0131"), "Germany map"
    LxAdd "Alt", "Bottom"
    LxAdd TX("Alt s\u0131n\u0131r"), "Lower bound"
    LxAdd TX("Alt\u0131nda kalan"), "Below"
    LxAdd TX("Ana k\u0131r\u0131l\u0131m?"), "Main breakdown?"
    LxAdd TX("Ana \u00F6l\u00E7\u00FC hangi s\u00FCtun?"), "Which column is the main measure?"
    LxAdd "Analiz", "Analysis"
    LxAdd TX("Anlad\u0131\u011F\u0131m:"), "What I understood:"
    LxAdd TX("Ara kutusuna yaz, Enter'a bas: liste azal\u0131r. Sat\u0131rlar\u0131 se\u00E7ip d\u00FC\u011Fmeye bas."), "Type in the search box and press Enter to narrow the list. Select rows and press the button."
    LxAdd TX("Aral\u0131k geni\u015Fli\u011Fi?"), "Band width?"
    LxAdd TX("Aral\u0131k grubu"), "Range group"
    LxAdd TX("Aral\u0131k kural\u0131. B\u00FCy\u00FCkten k\u00FC\u00E7\u00FC\u011Fe yaz, s\u0131n\u0131r:sonu\u00E7 bi\u00E7iminde:"), "Band rule. Write from largest to smallest as limit:result:"
    LxAdd TX("Aral\u0131\u011Fa g\u00F6re not ver (i\u00E7 i\u00E7e E\u011EER)"), "Grade by range (nested IF)"
    LxAdd TX("Arama ve ko\u015Fullu hesap"), "Lookup and conditional calc"
    LxAdd "Arama: ek", "Lookup: more"
    LxAdd "Aranan metin?", "Text to find?"
    LxAdd TX("Ard\u0131llar\u0131 izle"), "Trace dependents"
    LxAdd TX("Art\u0131\u015F"), "Increase"
    LxAdd TX("Ar\u015Fiv analizi"), "Archive analyses"
    LxAdd TX("Ar\u015Fiv demosu"), "Archive demo"
    LxAdd TX("Ar\u015Fiv klas\u00F6r\u00FC"), "Archive folder"
    LxAdd TX("Ar\u015Fiv raporu"), "Archive report"
End Sub

Private Sub LxLoad2()
    LxAdd "Atlanan:", "Skipped:"
    LxAdd TX("Avrupa haritas\u0131"), "Europe map"
    LxAdd TX("Avustralya haritas\u0131"), "Australia map"
    LxAdd "Ay", "Month"
    LxAdd TX("Ay ad\u0131"), "Month name"
    LxAdd TX("Ay ba\u015F\u0131"), "Month start"
    LxAdd TX("Ayk\u0131r\u0131 de\u011Fer (3 standart sapma)"), "Outlier (3 standard deviations)"
    LxAdd TX("Ayl\u0131k"), "Monthly"
    LxAdd TX("Ayl\u0131k faiz y\u00FCzdesi?"), "Monthly interest percentage?"
    LxAdd TX("Ayl\u0131k k\u0131yas"), "Monthly comparison"
    LxAdd TX("Ayl\u0131k performans"), "Monthly performance"
    LxAdd TX("Ayl\u0131k rapor"), "Monthly report"
    LxAdd TX("Ayl\u0131k seyir"), "Monthly trend"
    LxAdd TX("Ayl\u0131k tablo"), "Monthly table"
    LxAdd TX("Ayl\u0131k toplam"), "Monthly total"
    LxAdd TX("Ayn\u0131 Grup harfini ta\u015F\u0131yan tablolar alt alta birle\u015Fir. Farkl\u0131 harfler ayr\u0131 pano olur. Harfi de\u011Fi\u015Ftirerek gruplar\u0131 elle de birle\u015Ftirebilirsin."), "Tables with the same Grup letter are stacked together. Different letters make separate dashboards. Change the letter to merge groups by hand."
    LxAdd TX("Ayn\u0131 adl\u0131 ba\u015Fka bir dosya a\u00E7\u0131k. \u00D6nce onu kapat."), "Another file with the same name is open. Close it first."
    LxAdd TX("Ayn\u0131 i\u015Fleri Otopano men\u00FCs\u00FCndeki komutlar yapar:"), "The commands in the Otopano menu do the same jobs:"
    LxAdd TX("Ayn\u0131 m\u0131?"), "Same?"
    LxAdd TX("Ayr\u0131nt\u0131"), "Detail"
    LxAdd TX("Ayr\u0131nt\u0131l\u0131"), "Detailed"
    LxAdd TX("Ay\u0131kla"), "Extract"
    LxAdd TX("Ay\u0131kla ve maskele"), "Extract and mask"
    LxAdd TX("Ay\u0131klama ve maskeleme"), "Extract and mask"
    LxAdd TX("Azal\u0131\u015F"), "Decrease"
    LxAdd TX("A\u00C7IK"), "ON"
    LxAdd TX("A\u00E7ay\u0131m m\u0131?"), "Turn it on?"
    LxAdd TX("A\u00E7\u0131k"), "Light"
    LxAdd TX("A\u00E7\u0131kken Otopano yaln\u0131z Excel 2010'da da \u00E7al\u0131\u015Fan form\u00FCller yazar. Dosyay\u0131 eski Excel kullananlarla payla\u015Facaksan a\u00E7."), "When on, Otopano writes only formulas that also work in Excel 2010. Turn it on if you share the file with people on old Excel."
    LxAdd TX("A\u00E7\u0131klama"), "Description"
    LxAdd TX("A\u00E7\u0131lamad\u0131:"), "Could not open:"
    LxAdd TX("A\u00E7\u0131l\u0131r liste ekle"), "Add drop-down list"
    LxAdd TX("A\u00E7\u0131l\u0131r liste ve ba\u011Fl\u0131 resim eklendi. Listeden se\u00E7im yap\u0131nca resim de\u011Fi\u015Fir."), "A drop-down list and linked picture were added. The picture changes as you pick from the list."
    LxAdd TX("A\u011Fa\u00E7 haritas\u0131"), "Treemap"
    LxAdd TX("A\u011Fu"), "Aug"
    LxAdd TX("A\u015EA\u011EIYUVARLA"), "ROUNDDOWN"
    LxAdd "B", "K"
    LxAdd TX("BA\u011E_DE\u011E_DOLU_SAY: dolu h\u00FCcre"), "COUNTA: non-empty cells"
    LxAdd TX("BA\u011E_DE\u011E_SAY: say\u0131 adedi"), "COUNT: number of numbers"
    LxAdd TX("BUG\u00DCN: ge\u00E7en g\u00FCn"), "TODAY: days passed"
    LxAdd "BUL: metnin konumu", "FIND: position of text"
    LxAdd "Barkod", "Barcode"
    LxAdd "Barkod ekle (Code 128)", "Add barcode (Code 128)"
    LxAdd "Basit", "Simple"
    LxAdd TX("Ba\u011Flant\u0131"), "Link"
    LxAdd TX("Ba\u015Fa ne eklensin? (bo\u015F olabilir)"), "What to add at the start? (can be empty)"
    LxAdd TX("Ba\u015Fa veya sona ekle"), "Add to start or end"
    LxAdd TX("Ba\u015Fka ko\u015Ful eklensin mi?"), "Add another condition?"
    LxAdd TX("Ba\u015Fkas\u0131na vermek i\u00E7in bu dosyay\u0131 payla\u015Fabilirsin:"), "To give it to someone, share this file:"
    LxAdd TX("Ba\u015Flang\u0131\u00E7"), "Start"
    LxAdd TX("Ba\u015Flang\u0131\u00E7 i\u015Fareti?"), "Start marker?"
    LxAdd TX("Ba\u015Flang\u0131\u00E7 tarihi?"), "Start date?"
    LxAdd TX("Ba\u015Fl\u0131k"), "Title"
    LxAdd TX("Ba\u015Fl\u0131klar\u0131 temizle"), "Clean headers"
    LxAdd TX("Ba\u015Fl\u0131\u011F\u0131n alt\u0131nda veri yok."), "There is no data under the header."
    LxAdd TX("Ba\u015Ftaki s\u0131f\u0131r\u0131 tamamla"), "Pad leading zeros"
    LxAdd TX("Ba\u015Fvuru"), "Reference"
    LxAdd TX("Belirgin art\u0131\u015F"), "Marked rise"
    LxAdd TX("Belirgin d\u00FC\u015F\u00FC\u015F"), "Marked fall"
    LxAdd "Benzersiz", "Unique"
    LxAdd TX("Benzersiz liste \u00E7\u0131kar"), "Extract unique list"
    LxAdd "Benzersizleri vurgula", "Highlight unique values"
    LxAdd TX("Bir s\u00FCtun daha eklensin mi?"), "Add one more column?"
    LxAdd TX("Bir tam say\u0131 yaz."), "Type a whole number."
    LxAdd TX("Bir \u015Fey yazmad\u0131n."), "You did not type anything."
    LxAdd TX("Birden fazla benzer de\u011Fer var. \u00D6nerileni kontrol et."), "There is more than one similar value. Check the suggestion."
    LxAdd "Birikimli", "Cumulative"
    LxAdd TX("Birikimli de\u011Fer s\u0131f\u0131r\u0131n alt\u0131na indi\u011Fi i\u00E7in \u015Felalenin baz\u0131 \u00E7ubuklar\u0131 tam \u00F6l\u00E7ekli g\u00F6r\u00FCnmeyebilir. Tablo do\u011Frudur."), "Because the cumulative value drops below zero, some waterfall bars may not be to scale. The table is correct."
    LxAdd "Birikimli toplam", "Running total"
    LxAdd TX("Birim s\u00FCtunu (de\u011Fer = miktar \u00D7 birim)?"), TX("Unit price column (value = quantity \u00D7 unit)?")
    LxAdd "Birinci listede olup ikincide olmayanlar", "Items in the first list but not in the second"
    LxAdd TX("Birle\u015Fik"), "Merged"
    LxAdd TX("Birle\u015Fik Krall\u0131k haritas\u0131"), "United Kingdom map"
    LxAdd TX("Birle\u015Fik s\u00FCtun ve \u00E7izgi"), "Combined column and line"
    LxAdd TX("Birle\u015Ftir ve \u00F6zetle"), "Combine and summarise"
    LxAdd TX("Birle\u015Ftirilecek dosyalar\u0131 se\u00E7 (Ctrl ile birden \u00E7ok)"), "Select the files to combine (several with Ctrl)"
    LxAdd TX("Birle\u015Ftirilmi\u015F h\u00FCcreleri se\u00E7"), "Select merged cells"
    LxAdd TX("Birle\u015Ftirilmi\u015Fleri \u00E7\u00F6z, a\u015Fa\u011F\u0131 doldur"), "Unmerge and fill down"
    LxAdd TX("Birle\u015Ftirme durdu:"), "Combining stopped:"
    LxAdd TX("Birle\u015Ftirme raporu"), "Combine report"
    LxAdd TX("Biti\u015F"), "End"
    LxAdd TX("Biti\u015F i\u015Fareti?"), "End marker?"
    LxAdd TX("Biti\u015F tarihi?"), "End date?"
    LxAdd TX("Bi\u00E7im izni"), "Format permission"
    LxAdd TX("Bozuk T\u00FCrk\u00E7e harfleri onar\u0131r (\u00C4\u00B1 \u2192 \u0131)"), TX("Repairs broken Turkish letters (\u00C4\u00B1 \u2192 \u0131)")
    LxAdd TX("Bozuk T\u00FCrk\u00E7e karakter onar"), "Repair broken Turkish characters"
    LxAdd "Bozuk ad", "Broken name"
    LxAdd TX("Bo\u015F"), "Blank"
    LxAdd TX("Bo\u015F %"), "Blank %"
    LxAdd TX("Bo\u015F h\u00FCcreler neyle dolsun?"), "Fill empty cells with what?"
    LxAdd TX("Bo\u015F h\u00FCcreleri se\u00E7"), "Select empty cells"
    LxAdd TX("Bo\u015F h\u00FCcreleri vurgula"), "Highlight empty cells"
    LxAdd TX("Bo\u015F mu"), "Is blank"
    LxAdd TX("Bo\u015F sat\u0131rlar\u0131 sil"), "Delete empty rows"
    LxAdd TX("Bo\u015F s\u00FCtunlar\u0131 sil"), "Delete empty columns"
    LxAdd TX("Bo\u015Fluk veya g\u00F6r\u00FCnmez karakter"), "Space or invisible character"
    LxAdd TX("Bo\u015Fluklar\u0131 doldur"), "Fill blanks"
    LxAdd TX("Brezilya haritas\u0131"), "Brazil map"
    LxAdd TX("Bu Excel s\u00FCr\u00FCm\u00FCnde"), "In this Excel version"
    LxAdd TX("Bu Excel s\u00FCr\u00FCm\u00FCnde LAMBDA yok (Excel 2024 veya Microsoft 365 gerekir)."), "This Excel version has no LAMBDA (needs Excel 2024 or Microsoft 365)."
    LxAdd TX("Bu Excel s\u00FCr\u00FCm\u00FCnde kutu grafi\u011Fi yok (2016 ve sonras\u0131 gerekir). Yerine en d\u00FC\u015F\u00FCk, medyan ve en y\u00FCksek \u00E7izildi."), "This Excel version has no box chart (needs 2016 or later). Minimum, median and maximum were drawn instead."
    LxAdd TX("Bu Excel'de olmayan \u00F6zellik gerektirdi\u011Fi i\u00E7in eklenmedi (Excel 365 gerekir):"), "Not added because it needs a feature this Excel lacks (needs Excel 365):"
    LxAdd "Bu Excel'de yok (Excel 365 gerekir)", "Not in this Excel (needs Excel 365)"
    LxAdd "Bu Excel'de:", "In this Excel:"
    LxAdd TX("Bu adlar\u0131 bana iletirsen d\u00FCzeltirim."), "Send me these names and I will fix them."
    LxAdd "Bu alan zaten bir tablo.", "This range is already a table."
    LxAdd TX("Bu bir Otopano senaryosu de\u011Fil."), "This is not an Otopano scenario."
    LxAdd TX("Bu bir hesap sayfas\u0131. \u00D6nce ana tablonun bulundu\u011Fu sayfaya d\u00F6n."), "This is a calculation sheet. Go back to the sheet with the main table first."
    LxAdd TX("Bu c\u00FCmleden bir s\u00FCtun \u00E7\u0131karamad\u0131m:"), "I could not find a column in this sentence:"
    LxAdd TX("Bu dosyada Otopano sayfas\u0131 yok. \u00D6nce Dosyalar\u0131 tara d\u00FC\u011Fmesini kullan."), "This file has no Otopano sheet. Use the Scan files button first."
    LxAdd TX("Bu dosyada e\u015Fle\u015Fme raporu yok. \u00D6nce E\u015Fle\u015Fme kontrol\u00FCn\u00FC \u00E7al\u0131\u015Ft\u0131r."), "This file has no match report. Run the match check first."
    LxAdd TX("Bu dosyada k\u00FCp ba\u011Flant\u0131l\u0131 PivotTable bulunamad\u0131."), "No cube-connected PivotTable was found in this file."
    LxAdd TX("Bu dosyada makro yok. Form\u00FCller Form\u00FCller > Ad Y\u00F6neticisi'nde durur. Ba\u015Fka kitapta kullanmak i\u00E7in bu sayfay\u0131 o kitaba kopyala ya da eklentideki 'Form\u00FCl paketini bu kitaba ekle' komutunu \u00E7al\u0131\u015Ft\u0131r."), "This file has no macros. The formulas are under Formulas > Name Manager. To use them in another workbook, copy this sheet there or run 'Add the formula pack to this workbook' from the add-in."
    LxAdd TX("Bu dosyay\u0131 ba\u015Fkas\u0131na g\u00F6nderebilirsin. Yeni kay\u0131t ba\u015Flad\u0131."), "You can send this file to someone else. A new recording has started."
    LxAdd TX("Bu dosyay\u0131 makroya izin vermeden a\u00E7abilir ve payla\u015Fabilirsin. Form\u00FCller yaln\u0131z Excel 2024 ve Microsoft 365'te \u00E7al\u0131\u015F\u0131r."), "You can open and share this file without allowing macros. The formulas work only in Excel 2024 and Microsoft 365."
    LxAdd TX("Bu grafik i\u00E7in iki farkl\u0131 s\u00FCtun gerekir."), "This chart needs two different columns."
    LxAdd TX("Bu grafik i\u00E7in tabloda \u015Fu gerekli:"), "For this chart the table needs:"
    LxAdd TX("Bu g\u00F6r\u00FCn\u00FCm\u00FCn ad\u0131?"), "Name of this view?"
    LxAdd TX("Bu h\u00FCcre dolu. \u00DCzerine yaz\u0131ls\u0131n m\u0131?"), "This cell is not empty. Overwrite?"
    LxAdd TX("Bu kelimelerle komut bulunamad\u0131. Daha k\u0131sa yazmay\u0131 dene."), "No command found with these words. Try typing less."
    LxAdd TX("Bu kitapta eski Excel'de \u00E7al\u0131\u015Fmayacak form\u00FCl yok."), "This workbook has no formulas that would fail in old Excel."
    LxAdd "Bu panoda tooltip nerede olsun?", "Where should tooltips show on this dashboard?"
    LxAdd TX("Bu rapor i\u00E7in ana \u00F6l\u00E7\u00FCyle birlikte ilerleyen bir plan, hedef ya da b\u00FCt\u00E7e s\u00FCtunu gerekir. Program bunu de\u011Ferlerden arar; s\u00FCtunun ad\u0131 Hedef ya da B\u00FCt\u00E7e ise daha gev\u015Fek bir kontrolle de kabul eder."), "This report needs a plan, target or budget column that moves together with the main measure. The program looks for it in the values; if the column is named Target or Budget, a looser check is also accepted."
    LxAdd TX("Bu rapor i\u00E7in kategori s\u00FCtunu gerekir."), "This report needs a category column."
    LxAdd TX("Bu rapor i\u00E7in tarih s\u00FCtunu gerekir."), "This report needs a date column."
    LxAdd "Bu renkte", "With this colour"
    LxAdd "Bu sayfada", "On this sheet"
    LxAdd TX("Bu sayfada birle\u015Ftirilmi\u015F h\u00FCcre yok."), "This sheet has no merged cells."
    LxAdd TX("Bu sayfada veri do\u011Frulama kural\u0131 yok."), "This sheet has no data validation rules."
    LxAdd TX("Bu sayfada veri yok. \u00D6nce tablonun bulundu\u011Fu sayfay\u0131 a\u00E7."), "This sheet has no data. Open the sheet with the table first."
    LxAdd TX("Bu se\u00E7im i\u00E7in g\u00F6sterilecek veri yok."), "There is no data to show for this selection."
    LxAdd TX("Bu s\u00FCtun ayn\u0131 tabloda olmal\u0131."), "This column must be in the same table."
    LxAdd TX("Bu s\u00FCtun yap\u0131s\u0131 i\u00E7in kay\u0131tl\u0131 \u015Fablon var:"), "There is a saved template for this column layout:"
    LxAdd TX("Bu s\u00FCtunda de\u011Fer yok."), "This column has no values."
    LxAdd TX("Bu s\u00FCtunu bo\u015F olan"), "Rows with this column empty:"
    LxAdd "Bu tablo", "This table"
    LxAdd TX("Bu tablodaki de\u011Fer"), "Value in this table"
    LxAdd TX("Bu tablodaki de\u011Fer listedeki gibi yaz\u0131l\u0131r"), "The value in this table is rewritten as in the list"
    LxAdd TX("Bu tablodaki de\u011Fer metin, listedeki say\u0131."), "The value in this table is text, the one in the list is a number."
    LxAdd TX("Bu tablodaki de\u011Ferin"), "Of the value in this table"
    LxAdd TX("Bu tablodaki hangi s\u00FCtunun de\u011Feri arans\u0131n? Bir h\u00FCcre se\u00E7."), "Which column of this table should be looked up? Select a cell."
    LxAdd TX("Bu tablodaki yaz\u0131m eksik g\u00F6r\u00FCn\u00FCyor:"), "The spelling in this table looks incomplete:"
    LxAdd TX("Bu tablodan grafik \u00FCretilemiyor. Tablonun bir say\u0131 veya kategori s\u00FCtunu olmal\u0131."), "No chart can be made from this table. It needs a number or category column."
    LxAdd TX("Bu tabloya hangi s\u00FCtunlar gelsin? (\u00F6rnek: 2,3)"), "Which columns should come into this table? (e.g. 2,3)"
    LxAdd TX("Bu tabloyla di\u011Fer sayfalar aras\u0131nda ili\u015Fki bulunamad\u0131. Listeler ayn\u0131 dosyada ayr\u0131 sayfalarda olmal\u0131."), "No relationship found between this table and other sheets. The lists must be on separate sheets of the same file."
    LxAdd TX("Bu y\u0131l"), "This year"
    LxAdd TX("Bu \u015Fablon i\u00E7in uygun s\u00FCtun bulunamad\u0131."), "No suitable column was found for this template."
    LxAdd TX("Bulunamazsa ne yazs\u0131n?"), "What to write if not found?"
    LxAdd TX("Bulunamazsa ne yazs\u0131n? Bo\u015F b\u0131rak\u0131rsan #YOK g\u00F6r\u00FCn\u00FCr ve ka\u00E7 sat\u0131r\u0131n e\u015Fle\u015Fmedi\u011Fini s\u00F6ylerim."), "What to write if not found? If empty, #N/A shows and I will tell you how many rows did not match."
    LxAdd TX("Bulunan ili\u015Fkiler. Y\u00FCzde, bu tablodaki de\u011Ferlerin ka\u00E7\u0131n\u0131n listede bulundu\u011Fudur."), "Relationships found. The percentage is how many values of this table are found in the list."
    LxAdd TX("B\u00DCY\u00DCKHARF"), "UPPER"
    LxAdd TX("B\u00F6lge panosu"), "Region dashboard"
    LxAdd TX("B\u00F6l\u00FCml\u00FC hedef"), "Segmented target"
    LxAdd TX("B\u00FCt\u00E7e"), "Budget"
    LxAdd TX("B\u00FCt\u00E7e Gider/Ciro"), "Budget Cost/Revenue"
    LxAdd TX("B\u00FCt\u00E7e ciro var"), "Budget revenue present"
    LxAdd TX("B\u00FCt\u00E7e cirosu"), "Budget revenue"
    LxAdd TX("B\u00FCt\u00E7e cirosu eklensin mi? (B\u00FCt\u00E7e Gider/Ciro i\u00E7in)"), "Add budget revenue? (for budget cost/revenue)"
    LxAdd TX("B\u00FCt\u00E7e gideri"), "Budget cost"
    LxAdd TX("B\u00FCt\u00E7e gideri eklensin mi?"), "Add budget cost?"
    LxAdd TX("B\u00FCt\u00E7e sapmas\u0131"), "Budget variance"
    LxAdd TX("B\u00FCt\u00E7eye fark (puan)"), "Gap to budget (points)"
    LxAdd TX("B\u00FCt\u00FCn komutlar"), "All commands"
    LxAdd TX("B\u00FCy\u00FCk/k\u00FC\u00E7\u00FCk harf fark\u0131"), "Upper/lower case difference"
    LxAdd TX("Cinsiyet oran kart\u0131"), "Gender ratio card"
    LxAdd TX("Cinsiyet ve ya\u015F"), "Gender and age"
    LxAdd "Ciro", "Revenue"
    LxAdd "Ciro var", "Revenue present"
    LxAdd TX("Ciro verisi eklensin mi? (Gider/Ciro oran\u0131 i\u00E7in)"), "Add revenue data? (for the cost/revenue ratio)"
    LxAdd TX("Ctrl tu\u015Funa bas\u0131l\u0131 tutarak birle\u015Ftirilecek tablolar\u0131 ba\u015Fl\u0131klar\u0131yla birlikte se\u00E7, sonra tekrar \u00E7al\u0131\u015Ft\u0131r."), "Hold Ctrl and select the tables to combine with their headers, then run again."
    LxAdd TX("C\u00FCmle d\u00FCzeni"), "Sentence case"
    LxAdd TX("DEVRESEL_\u00D6DEME: ayl\u0131k taksit"), "PMT: monthly instalment"
    LxAdd "Dahil edilen tablo yok.", "No tables included."
    LxAdd TX("Dashboard \u015Fablonlar\u0131"), "Dashboard templates"
    LxAdd TX("Da\u011F\u0131l\u0131m"), "Scatter"
    LxAdd "Denetim", "Audit"
    LxAdd TX("Denetim ara\u00E7lar\u0131"), "Audit tools"
    LxAdd "Denetim raporu", "Audit report"
    LxAdd TX("Desen fonksiyonlar\u0131 (REGEX):"), "Pattern functions (REGEX):"
    LxAdd "Desenle bul", "Find by pattern"
End Sub

Private Sub LxLoad3()
    LxAdd "Detay", "Detail"
    LxAdd "Detaya git (drillthrough)", "Drill through"
    LxAdd TX("De\u011Fer"), "Value"
    LxAdd TX("De\u011Fer ="), "Value ="
    LxAdd TX("De\u011Fer alt\u0131 mini s\u00FCtunlar"), "Mini columns under value"
    LxAdd TX("De\u011Fer belirtmedin,"), "You gave no value,"
    LxAdd TX("De\u011Fer bulunamad\u0131:"), "Value not found:"
    LxAdd TX("De\u011Fer s\u00FCtunu (yoksa 0, miktar \u00D7 birim hesaplan\u0131r)?"), TX("Value column (0 if none; quantity \u00D7 unit is used)?")
    LxAdd TX("De\u011Fer s\u00FCtunu?"), "Value column?"
    LxAdd TX("De\u011Fer?"), "Value?"
    LxAdd TX("De\u011Fere g\u00F6re sayfalara b\u00F6l"), "Split into sheets by value"
    LxAdd TX("De\u011Ferler hangi i\u015Faretle ayr\u0131lm\u0131\u015F?"), "Which character separates the values?"
    LxAdd TX("De\u011Ferleri e\u015Fle (i\u00E7 i\u00E7e E\u011EER)"), "Map values (nested IF)"
    LxAdd TX("De\u011Ferleri yaz. \u00D6rnek: Evet;Hay\u0131r;Belki"), "Type the values. Example: Yes;No;Maybe"
    LxAdd TX("De\u011Ferlerin aras\u0131na ne konsun? Bo\u015Fluk i\u00E7in bo\u015Fluk yaz, hi\u00E7bir \u015Fey istemezsen sil."), "What goes between the values? Type a space for a space; delete it for nothing."
    LxAdd TX("De\u011Ferlerin bi\u00E7imi?"), "Format of the values?"
    LxAdd TX("De\u011Ferlerin bulundu\u011Fu s\u00FCtundan bir h\u00FCcre se\u00E7."), "Select a cell in the column with the values."
    LxAdd TX("De\u011Fi\u015Fecek taraf"), "Side to change"
    LxAdd TX("De\u011Fi\u015Fim"), "Change"
    LxAdd TX("De\u011Fi\u015Fimin en b\u00FCy\u00FCk kayna\u011F\u0131"), "Biggest source of change:"
    LxAdd TX("De\u011Fi\u015Fken geni\u015Flikli s\u00FCtun"), "Variable-width column"
    LxAdd TX("De\u011Fi\u015Ftirilecek metin?"), "Text to replace?"
    LxAdd "Dikey eksen?", "Vertical axis?"
    LxAdd TX("Dikkat: Listede ayn\u0131 de\u011Fer birden \u00E7ok kez ge\u00E7iyor. \u0130lk e\u015Fle\u015Fen sat\u0131r getirilir, sonu\u00E7lar yan\u0131lt\u0131c\u0131 olabilir. Devam edilsin mi?"), "Note: the same value appears more than once in the list. The first match is returned, so results may mislead. Continue?"
    LxAdd "Dilimleyici ekle", "Add slicer"
    LxAdd TX("Di\u011Fer"), "Other"
    LxAdd TX("Di\u011Fer ara\u00E7lar"), "Other tools"
    LxAdd TX("Di\u011Fer listede e\u015Fle\u015Fecek s\u00FCtundan bir h\u00FCcre se\u00E7."), "Select a cell in the matching column of the other list."
    LxAdd "Dolgulu radar", "Filled radar"
    LxAdd "Dolu", "Filled"
    LxAdd TX("Dolu h\u00FCcre"), "Non-empty cell"
    LxAdd TX("Dolu: kad\u0131n, bo\u015F: erkek"), "Filled: female, empty: male"
    LxAdd "Dosya", "File"
    LxAdd TX("Dosyada adland\u0131r\u0131lm\u0131\u015F aral\u0131k yok."), "The file has no named ranges."
    LxAdd TX("Dosyada d\u0131\u015F ba\u011Flant\u0131 yok."), "The file has no external links."
    LxAdd "Dosyalardan pano kur", "Build dashboard from files"
    LxAdd TX("Do\u011Frulama kural\u0131na uymayanlar"), "Cells breaking validation rules"
    LxAdd TX("Do\u011Frulamal\u0131 h\u00FCcreleri vurgula"), "Highlight cells with validation"
    LxAdd "Drillthrough nerede olsun?", "Where should drill-through be?"
    LxAdd "Durum", "Status"
    LxAdd "Durum spektrumu", "Status spectrum"
    LxAdd TX("Durum \u00F6zeti"), "Status summary"
    LxAdd TX("D\u00D6RTTEB\u0130RL\u0130K: birinci \u00E7eyrek"), "QUARTILE: first quartile"
    LxAdd TX("D\u00D6RTTEB\u0130RL\u0130K: \u00FC\u00E7\u00FCnc\u00FC \u00E7eyrek"), "QUARTILE: third quartile"
    LxAdd TX("D\u00DC\u015EEYARA: ba\u015Fka listeden de\u011Fer getir"), "VLOOKUP: get a value from another list"
    LxAdd TX("D\u00F6nem"), "Period"
    LxAdd TX("D\u00F6nem kar\u015F\u0131la\u015Ft\u0131rma"), "Period comparison"
    LxAdd TX("D\u00F6nem seyri"), "Period trend"
    LxAdd TX("D\u00F6nem sonu (hari\u00E7)"), "Period end (exclusive)"
    LxAdd TX("D\u00F6ng\u00FCsel ba\u015Fvuru bulunan sayfalarda ilk h\u00FCcre:"), "First cell on sheets with circular references:"
    LxAdd TX("D\u00F6ng\u00FCsel ba\u015Fvuru yok."), "No circular references."
    LxAdd TX("D\u00F6ng\u00FCsel ba\u015Fvurular\u0131 bul"), "Find circular references"
    LxAdd TX("D\u00FCnya haritas\u0131"), "World map"
    LxAdd TX("D\u00FCzelt"), "Fix"
    LxAdd TX("D\u0131\u015F ba\u011Flant\u0131"), "External link"
    LxAdd TX("D\u0131\u015F ba\u011Flant\u0131lar"), "External links"
    LxAdd TX("D\u0131\u015F ba\u011Flant\u0131lar\u0131 k\u0131r"), "Break external links"
    LxAdd TX("D\u0131\u015F ba\u011Flant\u0131lar\u0131 listele"), "List external links"
    LxAdd TX("D\u0131\u015F ba\u011Flant\u0131l\u0131 form\u00FClleri vurgula"), "Highlight formulas with external links"
    LxAdd TX("E-posta ay\u0131kla"), "Extract e-mail"
    LxAdd TX("E-posta, telefon, say\u0131 ay\u0131kla, maskele: Ay\u0131kla ve maskele"), "Extract e-mail, phone, number, mask: Extract and mask"
    LxAdd TX("EN\u00C7OK_OLAN"), "MODE"
    LxAdd TX("ETAR\u0130HL\u0130: iki tarih fark\u0131"), "DATEDIF: difference between two dates"
    LxAdd "Eki", "Oct"
    LxAdd TX("Eklenecek s\u00FCtundan bir h\u00FCcre se\u00E7."), "Select a cell in the column to add."
    LxAdd TX("Eklenen sat\u0131r"), "Rows added"
    LxAdd TX("Eklenti kuruldu ama sekme eklenemedi. D\u00FC\u011Fmeler Eklentiler sekmesinde, Otopano men\u00FCs\u00FCnde."), "The add-in was installed but the tab could not be added. The buttons are on the Add-ins tab, in the Otopano menu."
    LxAdd "Eksik:", "Missing:"
    LxAdd "En az gereken Excel", "Minimum Excel needed"
    LxAdd "En az?", "Minimum?"
    LxAdd TX("En b\u00FCy\u00FCk"), "Largest"
    LxAdd TX("En b\u00FCy\u00FC\u011Fe oran"), "Ratio to max"
    LxAdd TX("En d\u00FC\u015F\u00FCk"), "Lowest"
    LxAdd TX("En d\u00FC\u015F\u00FCk 10"), "Bottom 10"
    LxAdd TX("En d\u00FC\u015F\u00FCk kart\u0131"), "Lowest card"
    LxAdd TX("En iyi ve en k\u00F6t\u00FC"), "Best and worst"
    LxAdd TX("En k\u00FC\u00E7\u00FCk"), "Smallest"
    LxAdd TX("En uzun form\u00FCl"), "Longest formula"
    LxAdd TX("En uzun form\u00FCller"), "Longest formulas"
    LxAdd TX("En y\u00FCksek"), "Highest"
    LxAdd TX("En y\u00FCksek 10"), "Top 10"
    LxAdd TX("En y\u00FCksek kart\u0131"), "Highest card"
    LxAdd TX("En y\u00FCksek ortalama"), "Highest average"
    LxAdd TX("En \u00E7ok 500 h\u00FCcre se\u00E7."), "Select at most 500 cells."
    LxAdd TX("En \u00E7ok de\u011Fi\u015Fen"), "Changed most:"
    LxAdd TX("En \u00E7ok tekrar eden"), "Most frequent"
    LxAdd TX("En \u00E7ok?"), "Maximum?"
    LxAdd "Enf var", "Inflation present"
    LxAdd TX("Enf. \u00E7arpan\u0131"), "Infl. factor"
    LxAdd "Enflasyon", "Inflation"
    LxAdd TX("Enflasyon nas\u0131l verili?"), "How is inflation given?"
    LxAdd TX("Enflasyon ve b\u00FCt\u00E7e"), "Inflation and budget"
    LxAdd TX("Enflasyon, ciro ve b\u00FCt\u00E7e analizi"), "Inflation, revenue and budget analysis"
    LxAdd TX("Enflasyonlu ge\u00E7en y\u0131l"), "Last year with inflation"
    LxAdd TX("Enflasyonlu ge\u00E7en y\u0131l ve bu y\u0131l"), "Last year with inflation and this year"
    LxAdd "Erkek", "Man"
    LxAdd "Eski Excel denetimi", "Old Excel check"
    LxAdd TX("Eski Excel i\u00E7in bu h\u00FCcreleri de\u011Fere \u00E7evrilmi\u015F bir kopya olu\u015Fturay\u0131m m\u0131? As\u0131l dosyan de\u011Fi\u015Fmez."), "Create a copy for old Excel with these cells converted to values? Your original file does not change."
    LxAdd TX("Eski Excel kopyas\u0131 haz\u0131r:"), "Old Excel copy ready:"
    LxAdd "Eski Excel modu", "Old Excel mode"
    LxAdd TX("Eski Excel modu a\u00E7\u0131k. =OTO. form\u00FClleri eski Excel'de #AD? hatas\u0131 verir. Yine de ekleyeyim mi?"), "Old Excel mode is on. =OTO. formulas give #NAME? in old Excel. Add them anyway?"
    LxAdd TX("Eski Excel modu \u015Fu an"), "Old Excel mode is now"
    LxAdd "Eski Excel uyumluluk denetimi", "Old Excel compatibility check"
    LxAdd "Etiket", "Label"
    LxAdd TX("Etkile\u015Fimler"), "Interactions"
    LxAdd "Evet", "Yes"
    LxAdd TX("Evet: Dosya se\u00E7ece\u011Fim (birden \u00E7ok se\u00E7ebilirsin)"), "Yes: I will pick files (you can pick several)"
    LxAdd "Evet: Kesin olan", "Yes: the certain ones"
    LxAdd TX("Evet: Panom sayfas\u0131na ekle."), "Yes: add to the Panom sheet."
    LxAdd TX("Evet: Rapor sayfas\u0131 a\u00E7, tek tek bakay\u0131m."), "Yes: open a report sheet, I will check one by one."
    LxAdd TX("Evet: Tablodaki her sat\u0131r i\u00E7in ayr\u0131 hesapla (yeni s\u00FCtun a\u00E7\u0131l\u0131r)."), "Yes: calculate for each row of the table (a new column is added)."
    LxAdd TX("Evet: b\u00F6yle \u00E7iz"), "Yes: draw it like this"
    LxAdd "Evet: onunla kur", "Yes: build with it"
    LxAdd TX("Evet: tarih s\u00FCtunu. Hay\u0131r: y\u0131l ve ay ayr\u0131 s\u00FCtunlarda."), "Yes: a date column. No: year and month are in separate columns."
    LxAdd TX("Evet: \u00F6zeti kur"), "Yes: build the summary"
    LxAdd TX("Excel 2016 ve \u00F6ncesinde bozulur:"), "Breaks in Excel 2016 and earlier:"
    LxAdd "Excel 2019'da bozulur:", "Breaks in Excel 2019:"
    LxAdd "Excel 2021'de bozulur:", "Breaks in Excel 2021:"
    LxAdd "Excel 2024'te bozulur:", "Breaks in Excel 2024:"
    LxAdd TX("Excel Dosyas\u0131 (*.xlsx),*.xlsx"), "Excel file (*.xlsx),*.xlsx"
    LxAdd TX("Excel fare ipucu (b\u00FCt\u00FCn Excel)"), "Excel mouse tooltip (all of Excel)"
    LxAdd TX("Excel sat\u0131r s\u0131n\u0131r\u0131n\u0131 a\u015F\u0131yor ("), "exceeds the Excel row limit ("
    LxAdd TX("Excel s\u00FCr\u00FCm\u00FC ve eski Excel modu"), "Excel version and old Excel mode"
    LxAdd "Eyl", "Sep"
    LxAdd TX("E\u011EER: ko\u015Fula g\u00F6re yaz (VE, YADA dahil)"), "IF: write by condition (incl. AND, OR)"
    LxAdd TX("E\u011EERHATA: se\u00E7ili form\u00FClleri sar"), "IFERROR: wrap selected formulas"
    LxAdd TX("E\u011Filim \u00E7izgili da\u011F\u0131l\u0131m"), "Scatter with trend line"
    LxAdd TX("E\u011Fim (ilk ve son y\u0131l)"), "Slope (first and last year)"
    LxAdd TX("E\u011Fim grafi\u011Fi i\u00E7in en az iki y\u0131l gerekir."), "A slope chart needs at least two years."
    LxAdd TX("E\u015Fik s\u00FCtunu (miktar bunun alt\u0131nda m\u0131)?"), "Threshold column (is quantity below it)?"
    LxAdd TX("E\u015Fle\u015Fme d\u00FCzeltmelerini geri al"), "Undo match fixes"
    LxAdd TX("E\u015Fle\u015Fme d\u00FCzeltmelerini uygula"), "Apply match fixes"
    LxAdd TX("E\u015Fle\u015Fme kontrol\u00FC"), "Match check"
    LxAdd TX("E\u015Fle\u015Fme kontrol\u00FC: neden e\u015Fle\u015Fmiyor?"), "Match check: why no match?"
    LxAdd TX("E\u015Fle\u015Fme raporu"), "Match report"
    LxAdd TX("E\u015Fle\u015Ftirme kurulamad\u0131."), "The mapping could not be built."
    LxAdd TX("Faiz ve ay say\u0131 olmal\u0131."), "Rate and months must be numbers."
    LxAdd "Fark", "Difference"
    LxAdd "Fark (", "Difference ("
    LxAdd TX("Fark s\u00FCtunu"), "Difference column"
    LxAdd TX("Fark \u015Felalesi"), "Difference waterfall"
    LxAdd TX("Farkl\u0131 de\u011Fer"), "Distinct value"
    LxAdd TX("Farkl\u0131 yaz\u0131mlar\u0131 birle\u015Ftir"), "Merge different spellings"
    LxAdd "Filtre izni", "Filter permission"
    LxAdd "Filtre panelini kur veya yenile", "Build or refresh filter panel"
    LxAdd TX("Filtreleri uygula ve g\u00FCncelle"), "Apply filters and update"
    LxAdd TX("Filtreyle \u00E7\u0131kan:"), "Removed by filter:"
    LxAdd "Finans", "Finance"
    LxAdd "Finans panosu", "Finance dashboard"
    LxAdd "Finans raporu", "Finance report"
    LxAdd TX("Form\u00FCl"), "Formula"
    LxAdd TX("Form\u00FCl denetimi"), "Formula audit"
    LxAdd TX("Form\u00FCl dosyas\u0131n\u0131 nereye kaydedeyim?"), "Where should I save the formula file?"
    LxAdd TX("Form\u00FCl haritas\u0131"), "Formula map"
    LxAdd TX("Form\u00FCl haritas\u0131 \u00F6zeti"), "Formula map summary"
    LxAdd TX("Form\u00FCl metinleri"), "Formula texts"
    LxAdd TX("Form\u00FCl paketini bu kitaba ekle (=OTO.)"), "Add the formula pack to this workbook (=OTO.)"
    LxAdd TX("Form\u00FCl pay\u0131"), "Formula share"
    LxAdd TX("Form\u00FCl ve ara\u00E7lar"), "Formulas and tools"
    LxAdd TX("Form\u00FCl yaz"), "Write a formula"
    LxAdd TX("Form\u00FClleri de\u011Fere \u00E7evir"), "Convert formulas to values"
    LxAdd TX("Form\u00FClleri g\u00F6ster veya gizle"), "Show or hide formulas"
    LxAdd TX("Form\u00FClleri metin olarak \u00E7\u0131kar"), "Export formulas as text"
    LxAdd TX("Form\u00FClleri vurgula"), "Highlight formulas"
    LxAdd TX("Form\u00FCll\u00FC h\u00FCcreleri se\u00E7"), "Select formula cells"
    LxAdd TX("Fransa haritas\u0131"), "France map"
    LxAdd TX("Gauge hedefi kart\u0131"), "Gauge target card"
    LxAdd TX("Geli\u015Fim"), "Development"
    LxAdd "Genel rapor", "General report"
    LxAdd TX("Genel \u00F6zet"), "General summary"
    LxAdd TX("Ger\u00E7ekle\u015Fme"), "Achievement"
    LxAdd TX("Getirilecek s\u00FCtundan bir h\u00FCcre se\u00E7."), "Select a cell in the column to bring in."
    LxAdd TX("Ge\u00E7en y\u0131l"), "Last year"
    LxAdd TX("Ge\u00E7en y\u0131l Gider/Ciro"), "Last year Cost/Revenue"
    LxAdd TX("Ge\u00E7en y\u0131l ciro"), "Last year revenue"
    LxAdd TX("Ge\u00E7en y\u0131l\u0131n ayn\u0131 ay\u0131na"), "the same month last year"
    LxAdd TX("Ge\u00E7en y\u0131l\u0131n ayn\u0131 d\u00F6nemine g\u00F6re"), "vs the same period last year"
    LxAdd TX("Ge\u00E7mi\u015F"), "Passed"
    LxAdd TX("Gider/Ciro oran\u0131"), "Cost/Revenue ratio"
    LxAdd TX("Gizlemek veya geri a\u00E7mak istediklerinin numaras\u0131n\u0131 yaz (\u00F6rnek: 2,4). Kal\u0131c\u0131 silmek i\u00E7in grafi\u011Fi se\u00E7ip Delete'e bas."), "Type the numbers to hide or show (e.g. 2,4). To delete for good, select the chart and press Delete."
End Sub

Private Sub LxLoad4()
    LxAdd "Gizli", "Hidden"
    LxAdd TX("Gizli sat\u0131r s\u00FCtun"), "Hidden rows and columns"
    LxAdd TX("Gizli sat\u0131r ve s\u00FCtunlar\u0131 listele"), "List hidden rows and columns"
    LxAdd "Gizli sayfa", "Hidden sheet"
    LxAdd "Gizli sayfa yok.", "No hidden sheets."
    LxAdd "Gizli sayfalar", "Hidden sheets"
    LxAdd TX("Gizli sayfalar\u0131 a\u00E7"), "Unhide hidden sheets"
    LxAdd TX("Gizli sayfalar\u0131 listele"), "List hidden sheets"
    LxAdd "Grafik", "Chart"
    LxAdd "Grafik ekle", "Add chart"
    LxAdd TX("Grafik i\u00E7in k\u0131r\u0131l\u0131m ekle: b\u00F6lge baz\u0131nda, ayl\u0131k gibi."), "Add a breakdown for the chart, such as by region or monthly."
    LxAdd "Grafik listesi", "Chart list"
    LxAdd TX("Grafik listesi (hepsi, s\u00FCz\u00FClebilir)"), "Chart list (all, filterable)"
    LxAdd "Grafik ve pano", "Charts and dashboard"
    LxAdd TX("Grafikleri ekledikten sonra men\u00FCdeki Etkile\u015Fimler komutuyla grafik grafik se\u00E7ebilirsin."), "After adding charts, use Interactions in the menu to set them chart by chart."
    LxAdd TX("Grafikleri gizle veya a\u00E7"), "Hide or show charts"
    LxAdd TX("Grup hesab\u0131"), "Group calculation"
    LxAdd TX("Grup i\u00E7inde birikimli"), "Cumulative within group"
    LxAdd TX("Grup i\u00E7indeki pay"), "Share within group"
    LxAdd TX("Grup i\u00E7indeki s\u0131ra"), "Rank within group"
    LxAdd TX("Grup \u00F6zeti"), "Group summary"
    LxAdd TX("Grup \u00F6zeti, ABC, \u00E7apraz tablo: Birle\u015Ftir ve \u00F6zetle, Raporlar"), "Group summary, ABC, cross table: Combine and summarise, Reports"
    LxAdd TX("Grupla ve \u00F6zetle"), "Group and summarise"
    LxAdd TX("Gruptaki kay\u0131t say\u0131s\u0131"), "Records in group"
    LxAdd TX("G\u00DCN"), "DAY"
    LxAdd TX("G\u00F6r\u00FCn\u00FCm 1"), "View 1"
    LxAdd TX("G\u00F6r\u00FCn\u00FCr"), "Visible"
    LxAdd TX("G\u00F6r\u00FCn\u00FCr h\u00FCcreleri se\u00E7"), "Select visible cells"
    LxAdd TX("G\u00F6sterge"), "Gauge"
    LxAdd TX("G\u00FCn ad\u0131"), "Day name"
    LxAdd TX("G\u00FCn s\u00FCtunundan bir h\u00FCcre se\u00E7."), "Select a cell in the day column."
    LxAdd TX("G\u00FCn yaz (\u00F6rnek 15). \u00D6nceki ay: <   Sonraki ay: >   Bug\u00FCn: b"), "Type a day (e.g. 15). Previous month: <   Next month: >   Today: b"
    LxAdd TX("G\u00FCne\u015F patlamas\u0131"), "Sunburst"
    LxAdd TX("G\u00FCnl\u00FCk"), "Daily"
    LxAdd TX("G\u00FCvenlik nedeniyle atland\u0131:"), "Skipped for security:"
    LxAdd TX("HAFTANING\u00DCN\u00DC"), "WEEKDAY"
    LxAdd TX("Hafta numaras\u0131"), "Week number"
    LxAdd TX("Haftal\u0131k"), "Weekly"
    LxAdd "Halka", "Donut"
    LxAdd TX("Halka ilerleme kart\u0131"), "Ring progress card"
    LxAdd TX("Halter (iki \u00F6l\u00E7\u00FC fark\u0131)"), "Dumbbell (gap between two measures)"
    LxAdd TX("Hangi de\u011Ferin detay\u0131?"), "Detail of which value?"
    LxAdd TX("Hangi de\u011Ferle kar\u015F\u0131la\u015Ft\u0131r\u0131ls\u0131n?"), "Compare with which value?"
    LxAdd TX("Hangi de\u011Ferler? Birden \u00E7oksa ; ile ay\u0131r."), "Which values? Separate several with ;."
    LxAdd TX("Hangi grafi\u011Fin detay\u0131?"), "Detail of which chart?"
    LxAdd "Hangi grup?", "Which group?"
    LxAdd TX("Hangi g\u00F6r\u00FCn\u00FCm a\u00E7\u0131ls\u0131n?"), "Which view to open?"
    LxAdd TX("Hangi g\u00F6r\u00FCn\u00FCm silinsin?"), "Which view to delete?"
    LxAdd TX("Hangi kat\u0131na?"), "Multiple of what?"
    LxAdd TX("Hangi k\u0131r\u0131l\u0131m?"), "Which breakdown?"
    LxAdd TX("Hangi sayfalar alt alta birle\u015Fsin? (\u00F6rnek: 1,2,3)"), "Which sheets to stack? (e.g. 1,2,3)"
    LxAdd TX("Hangi say\u0131 s\u00FCtunu?"), "Which number column?"
    LxAdd TX("Hangi senaryo \u00E7al\u0131\u015Fs\u0131n? Tablonda bir h\u00FCcre se\u00E7ili olmal\u0131."), "Which scenario to run? A cell in your table must be selected."
    LxAdd TX("Hangi s\u00FCtuna g\u00F6re gruplans\u0131n?"), "Group by which column?"
    LxAdd TX("Hangi s\u00FCtunlar i\u00E7in dilimleyici kurulsun? (\u00F6rnek: 2,3)"), "Build slicers for which columns? (e.g. 2,3)"
    LxAdd TX("Hangi tablolar tarans\u0131n?"), "Which tables should be scanned?"
    LxAdd TX("Hangi \u015Fablonla kuray\u0131m? (uyum yaln\u0131z de\u011Ferlerden hesapland\u0131)"), "Which template should I use? (fit is computed from values only)"
    LxAdd "Hangisi?", "Which one?"
    LxAdd "Hareketli ortalama", "Moving average"
    LxAdd TX("Harfler ayn\u0131, nokta veya i\u015Faretler farkl\u0131."), "Same letters, different dots or marks."
    LxAdd "Harita", "Map"
    LxAdd "Hata", "Error"
    LxAdd TX("Hata t\u00FCr\u00FC \u00F6zeti"), "Error type summary"
    LxAdd TX("Hata \u00E7\u0131kan yerde ne yazs\u0131n? Bo\u015F b\u0131rak\u0131rsan bo\u015F g\u00F6r\u00FCn\u00FCr."), "What to write where there is an error? If empty, it shows blank."
    LxAdd TX("Hata \u00F6zeti"), "Error summary"
    LxAdd TX("Hatal\u0131"), "Error"
    LxAdd TX("Hatal\u0131 form\u00FCl"), "Formula with error"
    LxAdd TX("Hatal\u0131 form\u00FClleri se\u00E7"), "Select formulas with errors"
    LxAdd TX("Hatal\u0131 h\u00FCcreleri vurgula"), "Highlight error cells"
    LxAdd TX("Hatal\u0131 sat\u0131rlar\u0131 vurgula"), "Highlight rows with errors"
    LxAdd TX("Hay\u0131r"), "No"
    LxAdd TX("Hay\u0131r: A\u00E7\u0131k dosyadaki sayfalar ("), "No: sheets in the open file ("
    LxAdd TX("Hay\u0131r: Hi\u00E7bir \u015Feyi de\u011Fi\u015Ftirme."), "No: change nothing."
    LxAdd TX("Hay\u0131r: Yazaca\u011F\u0131m ko\u015Fula g\u00F6re tek sonu\u00E7 hesapla (bir h\u00FCcreye yaz\u0131l\u0131r)."), "No: calculate one result for a condition I type (written to one cell)."
    LxAdd TX("Hay\u0131r: Yeniden yazay\u0131m."), "No: let me retype."
    LxAdd TX("Hay\u0131r: d\u00FCzelteyim"), "No: let me fix it"
    LxAdd TX("Hay\u0131r: s\u00FCtunlar\u0131 ben se\u00E7eyim"), "No: let me choose the columns"
    LxAdd TX("Hay\u0131r: yeniden se\u00E7"), "No: choose again"
    LxAdd TX("Hay\u0131r: \u00D6nce tek tek bakaca\u011F\u0131m, rapor sayfas\u0131 a\u00E7."), "No: I will check one by one first, open a report sheet."
    LxAdd "Haz", "Jun"
    LxAdd "Hedef", "Target"
    LxAdd TX("Hedef ve ger\u00E7ekle\u015Fen"), "Target and actual"
    LxAdd TX("Hedef ve k\u0131yas"), "Target and comparison"
    LxAdd TX("Hedef \u00E7izgili \u00E7ubuk"), "Bar with target line"
    LxAdd TX("Her dosyan\u0131n yaln\u0131z ilk sayfas\u0131 se\u00E7ili geldi,"), "Only the first sheet of each file is selected,"
    LxAdd TX("Her hesapta yenilenen form\u00FCller"), "Volatile formulas"
    LxAdd "Hesap", "Calculation"
    LxAdd TX("Hesap? 1 = Topla, 2 = Ortalama, 3 = En b\u00FCy\u00FCk, 4 = En k\u00FC\u00E7\u00FCk"), "Calculation? 1 = Sum, 2 = Average, 3 = Max, 4 = Min"
    LxAdd "Hesap? 1 = Toplam, 2 = Ortalama", "Calculation? 1 = Sum, 2 = Average"
    LxAdd TX("Hesaplanacak say\u0131 s\u00FCtunundan bir h\u00FCcre se\u00E7. Ba\u015Fka sayfa da olabilir."), "Select a cell in the number column to calculate. It can be on another sheet."
    LxAdd TX("Hindistan haritas\u0131"), "India map"
    LxAdd "Huni", "Funnel"
    LxAdd TX("H\u00FCcre"), "Cell"
    LxAdd TX("H\u00FCcrede tekrarlar\u0131 kald\u0131r"), "Remove duplicates within cell"
    LxAdd TX("H\u00FCcreleri de\u011Fi\u015Ftir, Uygula d\u00FC\u011Fmesine bas. De\u011Fi\u015Fiklik mevcut panoya i\u015Flenir."), "Change the cells and press Apply. The change is applied to the current dashboard."
    LxAdd TX("H\u0131zl\u0131"), "Quick"
    LxAdd TX("H\u0131zl\u0131 tablo bi\u00E7imlendir"), "Quick table format"
    LxAdd TX("Is\u0131 tablosu"), "Heat table"
    LxAdd TX("Japonya haritas\u0131"), "Japan map"
    LxAdd TX("KAREK\u00D6K"), "SQRT"
    LxAdd "KDV dahil tutar", "Amount incl. VAT"
    LxAdd TX("KDV hari\u00E7 tutar"), "Amount excl. VAT"
    LxAdd TX("KDV y\u00FCzdesi?"), "VAT percentage?"
    LxAdd TX("KIRP: fazla bo\u015Fluklar\u0131 sil"), "TRIM: remove extra spaces"
    LxAdd TX("KPI kart\u0131"), "KPI card"
    LxAdd TX("KPI kart\u0131 ekle"), "Add KPI card"
    LxAdd TX("KPI kart\u0131 i\u00E7in s\u00FCtun numaralar\u0131 (\u00F6rnek: 3,4)"), "Column numbers for the KPI card (e.g. 3,4)"
    LxAdd TX("KPI ve de\u011Fi\u015Fim"), "KPI and change"
    LxAdd "KPI ve harita", "KPI and map"
    LxAdd "KPI ve hedef", "KPI and target"
    LxAdd TX("KPI ve k\u00FC\u00E7\u00FCk \u00E7izgi"), "KPI and sparkline"
    LxAdd TX("KPI ve mini s\u00FCtunlar"), "KPI and mini columns"
    LxAdd TX("KPI \u015Feridi"), "KPI strip"
    LxAdd "KUVVET", "POWER"
    LxAdd TX("Kabarc\u0131k"), "Bubble"
    LxAdd "Kademeli fark", "Step difference"
    LxAdd TX("Kad\u0131n"), "Woman"
    LxAdd TX("Kad\u0131n (say\u0131)"), "Female (count)"
    LxAdd TX("Kad\u0131n ve Erkek de\u011Ferli cinsiyet s\u00FCtunu"), TX("a gender column with Kad\u0131n and Erkek values")
    LxAdd "Kalan", "Remaining"
    LxAdd "Kalem", "Items"
    LxAdd "Kalem etkisi", "Item impact"
    LxAdd "Kalem kalem durum listesi", "Item-by-item status list"
    LxAdd TX("Kalem say\u0131s\u0131"), "Item count"
    LxAdd TX("Kalem say\u0131s\u0131 (ge\u00E7mi\u015F dahil)"), "Item count (incl. passed)"
    LxAdd TX("Kal\u0131p: # rakam, ? harf, * herhangi bir karakter"), "Pattern: # digit, ? letter, * any character"
    LxAdd TX("Kanada haritas\u0131"), "Canada map"
    LxAdd TX("Kapal\u0131"), "Off"
    LxAdd "Kapanan ay", "Closed month"
    LxAdd TX("Kapatay\u0131m m\u0131?"), "Turn it off?"
    LxAdd TX("Kar\u015F\u0131la\u015Ft\u0131r"), "Compare"
    LxAdd TX("Kar\u015F\u0131la\u015Ft\u0131rma i\u00E7in en az iki y\u0131l gerekir."), "A comparison needs at least two years."
    LxAdd TX("Kar\u015F\u0131la\u015Ft\u0131rma ve renk"), "Compare and colour"
    LxAdd TX("Kar\u015F\u0131la\u015Ft\u0131r\u0131lacak listenin s\u00FCtunundan bir h\u00FCcre se\u00E7. Ba\u015Fka sayfa veya a\u00E7\u0131k dosya olabilir."), "Select a cell in the column of the list to compare with. It can be on another sheet or open file."
    LxAdd TX("Kar\u015F\u0131la\u015Ft\u0131r\u0131lacak s\u00FCtundan bir h\u00FCcre se\u00E7."), "Select a cell in the column to compare."
    LxAdd "Kas", "Nov"
    LxAdd "Kategori", "Category"
    LxAdd TX("Kategori ba\u015F\u0131na toplam, b\u00FCy\u00FCkten k\u00FC\u00E7\u00FC\u011Fe"), "Total per category, largest first"
    LxAdd TX("Kategori s\u00FCtunu?"), "Category column?"
    LxAdd "Kaydedildi:", "Saved:"
    LxAdd TX("Kaydedilecek i\u015Flem yok. Excel'i a\u00E7t\u0131ktan sonra ekledi\u011Fin form\u00FCller otomatik kaydedilir."), "Nothing to save. Formulas you add after opening Excel are recorded automatically."
    LxAdd TX("Kayd\u0131 s\u0131f\u0131rla"), "Reset recording"
    LxAdd "Kaynak", "Source"
    LxAdd "Kaynak Dosya", "Source File"
    LxAdd "Kaynak Sayfa", "Source Sheet"
    LxAdd TX("Kaynak sayfa bulunamad\u0131:"), "Source sheet not found:"
    LxAdd "Kaynak:", "Source:"
    LxAdd TX("Kay\u0131t"), "Records"
    LxAdd TX("Kay\u0131t say\u0131s\u0131"), "Record count"
    LxAdd TX("Kay\u0131t tarihi (ya\u015F hesab\u0131)?"), "Record date (for age)?"
    LxAdd TX("Kay\u0131t temizlendi. Bundan sonraki form\u00FCller yeni senaryoya yaz\u0131l\u0131r."), "Recording cleared. Formulas from now on go into a new scenario."
    LxAdd TX("Kay\u0131tl\u0131 g\u00F6r\u00FCn\u00FCm yok."), "No saved view."
    LxAdd TX("Ka\u00E7 ay eklensin?"), "How many months to add?"
    LxAdd TX("Ka\u00E7 ay?"), "How many months?"
    LxAdd TX("Ka\u00E7 g\u00FCnde bir?"), "Every how many days?"
    LxAdd TX("Ka\u00E7 i\u015F g\u00FCn\u00FC?"), "How many working days?"
    LxAdd TX("Ka\u00E7 karakter al\u0131ns\u0131n?"), "How many characters to take?"
    LxAdd TX("Ka\u00E7 kez"), "How many times"
    LxAdd TX("Ka\u00E7 sat\u0131rl\u0131k ortalama?"), "Average over how many rows?"
    LxAdd TX("Ka\u00E7a b\u00F6l\u00FCns\u00FCn?"), "Divide into how many?"
    LxAdd TX("Ka\u00E7\u0131nc\u0131 karakterden ba\u015Flas\u0131n?"), "Start at which character?"
    LxAdd TX("Kelime say\u0131s\u0131"), "Word count"
    LxAdd TX("Kilitli h\u00FCcreleri vurgula"), "Highlight locked cells"
    LxAdd TX("Kilitsiz h\u00FCcreleri vurgula"), "Highlight unlocked cells"
    LxAdd TX("Kilometre ta\u015F\u0131 yol haritas\u0131"), "Milestone roadmap"
    LxAdd "Kimlik", "ID"
    LxAdd TX("Ki\u015Fisel veriyi maskeler"), "Masks personal data"
    LxAdd TX("Kom\u015Fular\u0131ndan farkl\u0131 form\u00FCl bulunamad\u0131."), "No formula differing from its neighbours was found."
    LxAdd TX("Kontrol grafi\u011Fi"), "Control chart"
    LxAdd "Konu", "Topic"
    LxAdd "Korelasyon", "Correlation"
    LxAdd TX("Korelasyon i\u00E7in en az iki say\u0131 s\u00FCtunu gerekir."), "Correlation needs at least two number columns."
    LxAdd "Korelasyon matrisi", "Correlation matrix"
    LxAdd TX("Korumal\u0131"), "Protected"
    LxAdd TX("Korumal\u0131 sayfa"), "Protected sheet"
    LxAdd TX("Ko\u015Ful"), "Condition"
    LxAdd TX("Ko\u015Ful do\u011Fruysa ne yazs\u0131n?"), "What to write if the condition is true?"
    LxAdd TX("Ko\u015Ful yanl\u0131\u015Fsa ne yazs\u0131n?"), "What to write if the condition is false?"
    LxAdd TX("Ko\u015Fullar nas\u0131l ba\u011Flans\u0131n?"), "How should the conditions combine?"
    LxAdd TX("Ko\u015Fullu bi\u00E7imli h\u00FCcreleri vurgula"), "Highlight cells with conditional formats"
End Sub

Private Sub LxLoad5()
    LxAdd TX("Ko\u015Fulun bak\u0131laca\u011F\u0131 s\u00FCtundan bir h\u00FCcre se\u00E7."), "Select a cell in the column the condition checks."
    LxAdd TX("Kullanamad\u0131\u011F\u0131m kelimeler:"), "Words I could not use:"
    LxAdd TX("Kullan\u0131lacak numara:"), "Number to use:"
    LxAdd TX("Kullan\u0131m"), "Usage"
    LxAdd "Kur?", "Rate?"
    LxAdd TX("Kural anla\u015F\u0131lamad\u0131. \u00D6rnek: 90:A;70:B;0:C"), "Rule not understood. Example: 90:A;70:B;0:C"
    LxAdd TX("Kural anla\u015F\u0131lamad\u0131. \u00D6rnek: Ege:Bat\u0131;Marmara:Kuzey"), "Rule not understood. Example: Aegean:West;Marmara:North"
    LxAdd TX("Kural: de\u011Fer:sonu\u00E7 bi\u00E7iminde"), "Rule: in value:result form"
    LxAdd TX("Kurala uymayan h\u00FCcre yok."), "No cells break the rule."
    LxAdd TX("Kurla \u00E7evir (kuru sen yazars\u0131n)"), "Convert at a rate (you type the rate)"
    LxAdd TX("Kurulum bitti. D\u00FC\u011Fmeler Eklentiler sekmesinde, Otopano men\u00FCs\u00FCnde. K\u0131sayol: Ctrl+Shift+Q."), "Setup finished. The buttons are on the Add-ins tab, in the Otopano menu. Shortcut: Ctrl+Shift+Q."
    LxAdd TX("Kurulum bitti. \u015Eeritte Otopano sekmesi a\u00E7\u0131ld\u0131. G\u00F6r\u00FCnmezse Excel'i kapat\u0131p a\u00E7."), "Setup finished. The Otopano tab is on the ribbon. If you do not see it, restart Excel."
    LxAdd TX("Kurulum olmad\u0131:"), "Setup failed:"
    LxAdd "Kutu", "Box"
    LxAdd TX("K\u00DC\u00C7\u00DCKHARF"), "LOWER"
    LxAdd TX("K\u00F6pr\u00FCler"), "Hyperlinks"
    LxAdd TX("K\u00F6pr\u00FCleri listele"), "List hyperlinks"
    LxAdd TX("K\u00FCmelenmi\u015F s\u00FCtun"), "Clustered column"
    LxAdd TX("K\u00FCm\u00FClatif"), "Cumulative"
    LxAdd TX("K\u00FCm\u00FClatif %"), "Cumulative %"
    LxAdd TX("K\u00FCm\u00FClatif da\u011F\u0131l\u0131m"), "Cumulative distribution"
    LxAdd TX("K\u00FCp"), "Cube"
    LxAdd TX("K\u00FCp filtreleri"), "Cube filters"
    LxAdd TX("K\u00FCp ve ar\u015Fiv"), "Cube and archive"
    LxAdd TX("K\u00FC\u00E7\u00FCk \u00E7izgili tablo"), "Table with sparklines"
    LxAdd TX("K\u00FC\u00E7\u00FCk \u00E7oklu grafikler"), "Small multiples"
    LxAdd TX("K\u0131r\u0131l\u0131m"), "Breakdown"
    LxAdd TX("K\u0131r\u0131l\u0131m raporu"), "Breakdown report"
    LxAdd TX("K\u0131yas ba\u015F\u0131"), "Comparison start"
    LxAdd TX("K\u0131yas sonu (hari\u00E7)"), "Comparison end (exclusive)"
    LxAdd TX("LAMBDA ve =OTO. form\u00FCl paketi:"), "LAMBDA and the =OTO. formula pack:"
    LxAdd TX("Link ay\u0131kla"), "Extract link"
    LxAdd "Liste", "List"
    LxAdd TX("Liste 'Eski Excel denetimi' sayfas\u0131nda."), "The list is on the 'Eski Excel denetimi' sheet."
    LxAdd "Liste nereden gelsin?", "Where should the list come from?"
    LxAdd TX("Listede olmayanlara ne yaz\u0131ls\u0131n?"), "What to write for values not in the list?"
    LxAdd "Listede yok", "Not in list"
    LxAdd TX("Listedeki de\u011Fer"), "Value in the list"
    LxAdd TX("Listedeki de\u011Fer bu tablodaki gibi yaz\u0131l\u0131r"), "The value in the list is rewritten as in this table"
    LxAdd TX("Listedeki de\u011Fer metin, bu tablodaki say\u0131."), "The value in the list is text, the one in this table is a number."
    LxAdd TX("Listedeki de\u011Ferin"), "Of the value in the list"
    LxAdd TX("Listedeki yaz\u0131m eksik g\u00F6r\u00FCn\u00FCyor:"), "The spelling in the list looks incomplete:"
    LxAdd TX("Listeden en az bir sat\u0131r se\u00E7."), "Select at least one row in the list."
    LxAdd TX("Listele ve \u00F6zetle"), "List and summarise"
    LxAdd "Lolipop", "Lollipop"
    LxAdd TX("MAK: en b\u00FCy\u00FCk"), "MAX: largest"
    LxAdd "MOD: kalan", "MOD: remainder"
    LxAdd "MUTLAK", "ABS"
    LxAdd TX("Madde i\u015Fareti ekle"), "Add bullet"
    LxAdd TX("Makrosuz form\u00FCl dosyas\u0131 haz\u0131r:"), "Macro-free formula file ready:"
    LxAdd TX("Makrosuz form\u00FCl dosyas\u0131 olu\u015Ftur"), "Create macro-free formula file"
    LxAdd TX("Mant\u0131k"), "Logic"
    LxAdd TX("Mant\u0131k: ek"), "Logic: more"
    LxAdd "Medyan", "Median"
    LxAdd TX("Meksika haritas\u0131"), "Mexico map"
    LxAdd "Metin", "Text"
    LxAdd TX("Metin QR kod i\u00E7in \u00E7ok uzun."), "The text is too long for a QR code."
    LxAdd TX("Metin i\u00E7eriyor mu"), "Contains text"
    LxAdd TX("Metin kay\u0131tl\u0131 say\u0131lar\u0131 se\u00E7"), "Select numbers stored as text"
    LxAdd TX("Metin olarak kay\u0131tl\u0131 say\u0131 yok."), "No numbers stored as text."
    LxAdd "Metin: ek", "Text: more"
    LxAdd TX("Metin: kelime ve i\u015Faret"), "Text: words and markers"
    LxAdd TX("Metindeki ilk ba\u011Flant\u0131"), "First link in the text"
    LxAdd "Metindeki ilk e-posta", "First e-mail in the text"
    LxAdd TX("Metindeki ilk say\u0131 (1.250,75 \u2192 1250,75)"), TX("First number in the text (1.250,75 \u2192 1250,75)")
    LxAdd TX("Mevcut de\u011Fer"), "Current value"
    LxAdd TX("Mevcut pano sayfalar\u0131 silinip yeniden kurulacak. Elle yapt\u0131\u011F\u0131n de\u011Fi\u015Fiklikler gider. Devam edilsin mi?"), "The current dashboard sheets will be deleted and rebuilt. Manual changes will be lost. Continue?"
    LxAdd "Mevsimsellik", "Seasonality"
    LxAdd "Mevsimsellik tablosu", "Seasonality table"
    LxAdd TX("Miktar hangi s\u00FCtunda?"), "Which column holds the quantity?"
    LxAdd "Mn", "M"
    LxAdd TX("M\u00FC\u015Fteri panosu"), "Customer dashboard"
    LxAdd TX("M\u0130N: en k\u00FC\u00E7\u00FCk"), "MIN: smallest"
    LxAdd "N. kelime; -1 son kelime", "Nth word; -1 is the last word"
    LxAdd TX("Nas\u0131l bir grafik istiyorsun?"), "What kind of chart do you want?"
    LxAdd TX("Ne de\u011Fi\u015Fti? (k\u0131yas d\u00F6nemine g\u00F6re fark)"), "What changed? (difference vs comparison period)"
    LxAdd "Ne yapar", "What it does"
    LxAdd "Ne yapmak istiyorsun?", "What do you want to do?"
    LxAdd "Ne yapmak istiyorsun? (Ctrl+Shift+Q)", "What do you want to do? (Ctrl+Shift+Q)"
    LxAdd "Ne yapmak istiyorsun? (komut ara)", "What do you want to do? (search commands)"
    LxAdd TX("Ne yapmak istiyorsun? Birka\u00E7 kelime yaz."), "What do you want to do? Type a few words."
    LxAdd "Neden", "Reason"
    LxAdd "Nesne", "Object"
    LxAdd "Nis", "Apr"
    LxAdd "Nokta", "Dot"
    LxAdd TX("Noktalama fark\u0131"), "Punctuation difference"
    LxAdd TX("Nominal de\u011Fi\u015Fim"), "Nominal change"
    LxAdd "Numara", "Number"
    LxAdd "ORTALAMA", "AVERAGE"
    LxAdd "ORTANCA", "MEDIAN"
    LxAdd "OTO. paketi,", "OTO. pack,"
    LxAdd "Oca", "Jan"
    LxAdd TX("Olas\u0131 yaz\u0131m hatas\u0131"), "Possible typo"
    LxAdd "Onay kutusu ekle", "Add checkbox"
    LxAdd "Operasyon panosu", "Operations dashboard"
    LxAdd "Oran", "Ratio"
    LxAdd "Oran veya marj (A / B)", "Ratio or margin (A / B)"
    LxAdd "Ortalama", "Average"
    LxAdd TX("Otomatik s\u0131\u011Fd\u0131r"), "AutoFit"
    LxAdd "Otomatik tasarla", "Auto design"
    LxAdd TX("Otopano bu Excel'de b\u00FCt\u00FCn komutlar\u0131 klasik form\u00FCllerle \u00E7al\u0131\u015Ft\u0131r\u0131r. Yapman gereken bir \u015Fey yok."), "In this Excel, Otopano runs every command with classic formulas. Nothing to do."
    LxAdd TX("Otopano form\u00FCl paketi"), "Otopano formula pack"
    LxAdd TX("Otopano i\u015Flemini geri al"), "Undo the Otopano action"
    LxAdd TX("Otopano \u015Fu klas\u00F6re eklenti olarak kaydedilip etkinle\u015Ftirilecek:"), "Otopano will be saved as an add-in in this folder and turned on:"
    LxAdd TX("Otopano \u015Fu klas\u00F6re eklenti olarak kurulacak ve Excel'e kendi sekmesi eklenecek:"), "Otopano will be installed as an add-in in this folder and get its own Excel tab:"
    LxAdd TX("PAR\u00C7AAL"), "MID"
    LxAdd "PDF olarak kaydet", "Save as PDF"
    LxAdd "Pano", "Dashboard"
    LxAdd "Pano kur", "Build dashboard"
    LxAdd "Pano kur (dosyalardan)", "Build dashboard (from files)"
    LxAdd TX("Pano kurulamad\u0131:"), "Dashboard could not be built:"
    LxAdd "Pano: grup", "Dashboard: group"
    LxAdd "Panoda", "On dashboard"
    LxAdd TX("Panoda PivotTable grafi\u011Fi yok."), "There is no PivotTable chart on the dashboard."
    LxAdd TX("Panoda detay\u0131 a\u00E7\u0131labilen grafik yok. Da\u011F\u0131l\u0131m ve histogram grafikleri PivotTable kullanmad\u0131\u011F\u0131 i\u00E7in detay a\u00E7maz."), "No chart on the dashboard can drill through. Scatter and histogram charts do not use PivotTables, so they cannot."
    LxAdd "Panoda grafik yok.", "There are no charts on the dashboard."
    LxAdd TX("Panom sayfas\u0131 hen\u00FCz yok. Listeden grafik ekle."), "There is no Panom sheet yet. Add a chart from the list."
    LxAdd TX("Panom sayfas\u0131 yok."), "There is no Panom sheet."
    LxAdd "Panoya git", "Go to dashboard"
    LxAdd "Panoyu yenile", "Refresh dashboard"
    LxAdd "Pasta", "Pie"
    LxAdd "Pay", "Share"
    LxAdd TX("Pay ve par\u00E7a"), "Share and part"
    LxAdd "Pazarlama panosu", "Marketing dashboard"
    LxAdd "Piktogram cinsiyet", "Gender pictogram"
    LxAdd "Pivot izni", "Pivot permission"
    LxAdd TX("Pivot kayna\u011F\u0131 otomatik g\u00FCncellenemedi. Yeni sat\u0131rlar i\u00E7in grafikleri yeniden ekle."), "The pivot source could not update by itself. Add the charts again to include new rows."
    LxAdd TX("PivotTable k\u00FCp ba\u011Flant\u0131l\u0131 olmad\u0131\u011F\u0131 i\u00E7in listeye girmedi."), "PivotTable is not connected to a cube, so it was not listed."
    LxAdd TX("PivotTable uyguland\u0131"), "PivotTables updated"
    LxAdd TX("Pivotu a\u00E7 (uzun bi\u00E7im)"), "Unpivot (long format)"
    LxAdd TX("Plan / hedef s\u00FCtunu?"), "Plan / target column?"
    LxAdd "Pratik", "Handy"
    LxAdd TX("Program bu veriyi \u015F\u00F6yle okudu:"), "How the program read this data:"
    LxAdd TX("Program \u015Funlar\u0131 fark etti:"), "The program noticed:"
    LxAdd "Proje panosu", "Project dashboard"
    LxAdd "Proje raporu", "Project report"
    LxAdd TX("Proje ve s\u00FCre\u00E7"), "Project and process"
    LxAdd TX("Pt  Sa  \u00C7a  Pe  Cu  Ct  Pz"), "Mo  Tu  We  Th  Fr  Sa  Su"
    LxAdd "Pzt", "Mon"
    LxAdd "QR kod", "QR code"
    LxAdd "QR kod ekle", "Add QR code"
    LxAdd "Rapor", "Report"
    LxAdd "Rapor filtresi", "Report filter"
    LxAdd TX("Rapor sayfas\u0131nda D\u00FCzelt s\u00FCtununu Evet veya Hay\u0131r yap, gerekirse \u00F6nerilen de\u011Feri de\u011Fi\u015Ftir. Sonra men\u00FCden E\u015Fle\u015Fme d\u00FCzeltmelerini uygula'y\u0131 se\u00E7."), TX("On the report sheet set the D\u00FCzelt column to Evet or Hay\u0131r, and change the suggested value if needed. Then choose Apply match fixes in the menu.")
    LxAdd "Raporlar", "Reports"
    LxAdd TX("Renge g\u00F6re say ve topla"), "Count and sum by colour"
    LxAdd TX("Rengi al\u0131nacak h\u00FCcreyi se\u00E7."), "Select the cell to take the colour from."
    LxAdd TX("Rengi \u00F6rnek al\u0131nacak h\u00FCcreyi se\u00E7."), "Select the cell whose colour to copy."
    LxAdd "Renk kodu:", "Colour code:"
    LxAdd TX("Renk se\u00E7ici: rengi uygula veya kodunu al"), "Colour picker: apply a colour or get its code"
    LxAdd TX("Resimli do\u011Frulama"), "Picture validation"
    LxAdd TX("SAYIYA\u00C7EV\u0130R"), "NUMBERVALUE"
    LxAdd TX("SA\u011EDAN"), "RIGHT"
    LxAdd TX("SER\u0130AY: ay sonu"), "EOMONTH: month end"
    LxAdd TX("SER\u0130TAR\u0130H: ay ekle"), "EDATE: add months"
    LxAdd "SOLDAN", "LEFT"
    LxAdd "STDSAPMA", "STDEV"
    LxAdd "Sabit", "Constant"
    LxAdd TX("Sabit de\u011Ferleri se\u00E7"), "Select constants"
    LxAdd TX("Sabit de\u011Ferleri vurgula"), "Highlight constants"
    LxAdd TX("Sabit say\u0131 adedi"), "Constant number count"
    LxAdd TX("Sabit say\u0131l\u0131 form\u00FCl"), "Formula with hard-coded number"
    LxAdd "Sapma %", "Deviation %"
    LxAdd TX("Sar\u0131 s\u00FCtuna de\u011Fer yaz. Birden \u00E7ok de\u011Feri ; ile ay\u0131r. Filtreyi kald\u0131rmak i\u00E7in T\u00FCm\u00FC yaz. Bo\u015F sat\u0131ra dokunulmaz. G\u00FCncellenen veri ar\u015Five de yaz\u0131l\u0131r."), TX("Type values in the yellow column. Separate several values with ;. Type T\u00FCm\u00FC to clear a filter. Empty rows are left alone. Updated data is also written to the archive.")
    LxAdd TX("Sat\u0131n alma panosu"), "Purchasing dashboard"
    LxAdd TX("Sat\u0131r"), "Row"
    LxAdd TX("Sat\u0131r en b\u00FCy\u00FC\u011F\u00FC"), "Row maximum"
    LxAdd TX("Sat\u0131r en k\u00FC\u00E7\u00FC\u011F\u00FC"), "Row minimum"
    LxAdd TX("Sat\u0131r hesab\u0131: topla, ortalama, en b\u00FCy\u00FCk, en k\u00FC\u00E7\u00FCk"), "Row calc: sum, average, max, min"
    LxAdd TX("Sat\u0131r ortalamas\u0131"), "Row average"
    LxAdd TX("Sat\u0131r say\u0131s\u0131"), "Row count"
    LxAdd TX("Sat\u0131r s\u00FCtunu?"), "Row column?"
    LxAdd TX("Sat\u0131r toplam\u0131"), "Row total"
    LxAdd TX("Sat\u0131rlar y\u0131l i\u00E7inde toplan\u0131r."), "Rows are summed within the year."
    LxAdd TX("Sat\u0131rlar\u0131 g\u00F6ster"), "Show rows"
    LxAdd TX("Sat\u0131rlar\u0131 s\u0131rayla renklendir"), "Band rows"
    LxAdd TX("Sat\u0131\u015F panosu"), "Sales dashboard"
    LxAdd TX("Sat\u0131\u015F raporu"), "Sales report"
    LxAdd TX("Sat\u0131\u015F seyri"), "Sales trend"
    LxAdd "Sayfa", "Sheet"
End Sub

Private Sub LxLoad6()
    LxAdd TX("Sayfa bulunamad\u0131."), "Sheet not found."
    LxAdd TX("Sayfa i\u00E7indekiler listesi"), "Sheet table of contents"
    LxAdd "Sayfa koruma", "Sheet protection"
    LxAdd TX("Sayfa koruma \u00F6zeti"), "Sheet protection summary"
    LxAdd "Sayfalar", "Sheets"
    LxAdd TX("Sayfalar\u0131 alt alta birle\u015Ftir"), "Stack sheets"
    LxAdd TX("Sayfalar\u0131 listele"), "List sheets"
    LxAdd TX("Sayfay\u0131 PDF yap"), "Save sheet as PDF"
    LxAdd TX("Say\u0131"), "Number"
    LxAdd TX("Say\u0131 adedi"), "Count of numbers"
    LxAdd TX("Say\u0131 ay\u0131kla"), "Extract numbers"
    LxAdd TX("Say\u0131 metin olarak kay\u0131tl\u0131"), "Number stored as text"
    LxAdd TX("Say\u0131 m\u0131 (ESAYIYSA)"), "Is number (ISNUMBER)"
    LxAdd TX("Say\u0131 ve istatistik"), "Numbers and statistics"
    LxAdd TX("Say\u0131 yaz."), "Type a number."
    LxAdd TX("Say\u0131, metin veya =C2 gibi h\u00FCcre yazabilirsin."), "You can type a number, text or a cell like =C2."
    LxAdd TX("Say\u0131: ek"), "Number: more"
    LxAdd TX("Say\u0131: s\u00FCtun hesab\u0131"), "Number: column calc"
    LxAdd TX("Say\u0131y\u0131 T\u00FCrk\u00E7e yaz\u0131yla yazar"), "Writes a number in Turkish words"
    LxAdd TX("Say\u0131y\u0131 yaz\u0131ya \u00E7evir"), "Number to words"
    LxAdd TX("Sa\u011Fdan ka\u00E7 karakter?"), "How many characters from the right?"
    LxAdd "Senaryo", "Scenario"
    LxAdd TX("Senaryo dosyas\u0131 bo\u015F."), "The scenario file is empty."
    LxAdd TX("Senaryo se\u00E7"), "Choose a scenario"
    LxAdd TX("Senaryo \u00E7al\u0131\u015Ft\u0131r"), "Run scenario"
    LxAdd "Senaryoyu kaydet", "Save scenario"
    LxAdd "Seyir", "Trend"
    LxAdd TX("Se\u00E7enek adlar\u0131n\u0131n oldu\u011Fu s\u00FCtundan bir h\u00FCcre se\u00E7. Resimler hemen sa\u011F\u0131ndaki h\u00FCcrelerin \u00FCst\u00FCnde durmal\u0131."), "Select a cell in the column with the option names. The pictures must sit on the cells just to the right."
    LxAdd TX("Se\u00E7ilen s\u00FCtunlardan tarih ve tutar okunamad\u0131."), "Dates and amounts could not be read from the selected columns."
    LxAdd TX("Se\u00E7ilenleri panodan \u00E7\u0131kar"), "Remove selected from dashboard"
    LxAdd TX("Se\u00E7ilenleri panoya ekle"), "Add selected to dashboard"
    LxAdd TX("Se\u00E7ili alan\u0131n de\u011Ferlerini getir"), "Get values of the selected field"
    LxAdd TX("Se\u00E7ili h\u00FCcrelerde form\u00FCl yok."), "The selected cells have no formulas."
    LxAdd TX("Se\u00E7ili s\u00FCtunlarda say\u0131 yok. Say\u0131lar metin olarak kay\u0131tl\u0131 olabilir, \u00F6nce Say\u0131ya \u00E7evir'i dene."), "The selected columns have no numbers. They may be stored as text; try Convert to number first."
    LxAdd TX("Se\u00E7ili tablolar\u0131 alt alta birle\u015Ftir"), "Stack selected tables"
    LxAdd TX("Se\u00E7imde T\u00FCrk\u00E7e karakter onar"), "Repair Turkish characters in selection"
    LxAdd TX("Se\u00E7imde bo\u015Fluklar\u0131 sil"), "Remove spaces in selection"
    LxAdd TX("Se\u00E7imde metni say\u0131ya \u00E7evir"), "Convert text to numbers in selection"
    LxAdd TX("Se\u00E7imde metni tarihe \u00E7evir"), "Convert text to dates in selection"
    LxAdd "Silinen adlar:", "Deleted names:"
    LxAdd TX("Soldan ka\u00E7 karakter?"), "How many characters from the left?"
    LxAdd TX("Soldan ka\u00E7 s\u00FCtun sabit kals\u0131n? Geri kalanlar alt alta a\u00E7\u0131l\u0131r."), "How many columns from the left stay fixed? The rest are unpivoted below."
    LxAdd TX("Son d\u00F6nem"), "Last period"
    LxAdd TX("Son d\u00F6nem hen\u00FCz tamamlanmad\u0131\u011F\u0131 i\u00E7in \u00F6zet bir \u00F6nceki d\u00F6nem \u00FCzerinden."), "The last period is not complete yet, so the summary uses the one before."
    LxAdd TX("Son i\u015Flemi geri al"), "Undo last action"
    LxAdd "Son kelime", "Last word"
    LxAdd TX("Son n sat\u0131r\u0131n ortalamas\u0131"), "Average of the last n rows"
    LxAdd TX("Sona ne eklensin? (bo\u015F olabilir)"), "What to add at the end? (can be empty)"
    LxAdd TX("Sonucu g\u00F6r (\u00D6rnek veri,"), "See the result (sample data,"
    LxAdd TX("Sonuna ne eklensin? (\u00F6rnek: TL)"), "What to add at the end? (e.g. USD)"
    LxAdd TX("Sonu\u00E7"), "Result"
    LxAdd TX("Sonu\u00E7 hangi h\u00FCcreye yaz\u0131ls\u0131n?"), "Which cell should the result go to?"
    LxAdd TX("Sonu\u00E7 neyle verilsin?"), "How should the result be given?"
    LxAdd TX("Sonu\u00E7 olarak getirilecek s\u00FCtundan bir h\u00FCcre se\u00E7."), "Select a cell in the column to return as the result."
    LxAdd "Standart sapma", "Standard deviation"
    LxAdd TX("Stok da\u011F\u0131l\u0131m\u0131"), "Stock distribution"
    LxAdd "Stok panosu", "Inventory dashboard"
    LxAdd "Stok raporu", "Inventory report"
    LxAdd "Stok seyri", "Stock trend"
    LxAdd TX("S\u00FCre (g\u00FCn)"), "Duration (days)"
    LxAdd TX("S\u00FCre\u00E7 ve darbo\u011Faz"), "Process and bottleneck"
    LxAdd TX("S\u00FCtun"), "Column"
    LxAdd TX("S\u00FCtun ba\u015Fl\u0131\u011F\u0131 olacak s\u00FCtun?"), "Column that becomes the headers?"
    LxAdd TX("S\u00FCtun ve \u00E7ubuk"), "Column and bar"
    LxAdd TX("S\u00FCtunlar"), "Columns"
    LxAdd TX("S\u00FCtunlar:"), "Columns:"
    LxAdd TX("S\u00FCtunlar\u0131 birle\u015Ftir"), "Combine columns"
    LxAdd TX("S\u0131namada \u00E7al\u0131\u015Fmad\u0131"), "Failed the test"
    LxAdd TX("S\u0131namada \u00E7al\u0131\u015Fmad\u0131\u011F\u0131 i\u00E7in kald\u0131r\u0131ld\u0131:"), "Removed because it failed the test:"
    LxAdd TX("S\u0131n\u0131f"), "Class"
    LxAdd TX("S\u0131ra"), "Rank"
    LxAdd TX("S\u0131ra: b\u00FCy\u00FCkten k\u00FC\u00E7\u00FC\u011Fe"), "Rank: largest to smallest"
    LxAdd TX("S\u0131radaki form\u00FCle ge\u00E7ilsin mi?"), "Go on to the next formula?"
    LxAdd TX("S\u0131ralama"), "Ranking"
    LxAdd TX("S\u0131ralama de\u011Fi\u015Fimi"), "Rank change"
    LxAdd TX("S\u0131rayla ekle ve senaryo"), "Step by step and scenario"
    LxAdd TX("S\u0131rayla form\u00FCl ekle"), "Add formulas step by step"
    LxAdd "TABANAYUVARLA", "FLOOR"
    LxAdd "TAMSAYI", "INT"
    LxAdd TX("TAM\u0130\u015EG\u00DCN\u00DC: i\u015F g\u00FCn\u00FC fark\u0131"), "NETWORKDAYS: working days between"
    LxAdd TX("TAR\u0130H: y\u0131l, ay, g\u00FCnden tarih"), "DATE: date from year, month, day"
    LxAdd "TAVANAYUVARLA", "CEILING"
    LxAdd TX("TC kimlik no bi\u00E7im kontrol\u00FC"), "Turkish ID number format check"
    LxAdd TX("TEM\u0130Z + KIRP"), "CLEAN + TRIM"
    LxAdd "TOPLA", "SUM"
    LxAdd "Taban", "Base"
    LxAdd "Tablo", "Table"
    LxAdd TX("Tabloda bu grafik i\u00E7in uygun s\u00FCtun yok:"), "The table has no suitable column for this chart:"
    LxAdd TX("Tabloda bu haritan\u0131n b\u00F6lge adlar\u0131yla e\u015Fle\u015Fen bir s\u00FCtun bulunamad\u0131. Adlar haritadakiyle ayn\u0131 olmal\u0131."), "No column matching this map's region names was found. The names must match the map."
    LxAdd TX("Tabloda cinsiyet s\u00FCtunu bulunamad\u0131. De\u011Ferler Kad\u0131n ve Erkek olmal\u0131."), TX("No gender column was found. Values must be Kad\u0131n and Erkek (or Female and Male).")
    LxAdd TX("Tabloda il adlar\u0131ndan olu\u015Fan s\u00FCtun bulunamad\u0131."), "No column of Turkish province names was found."
    LxAdd TX("Tabloda say\u0131 s\u00FCtunu yok."), "The table has no number column."
    LxAdd TX("Tablodaki b\u00FCt\u00FCn kalemler"), "All items in the table"
    LxAdd TX("Tablodaki sat\u0131r"), "Rows in the table"
    LxAdd TX("Tablolar aras\u0131 ili\u015Fki"), "Relationship between tables"
    LxAdd TX("Tablonun ba\u015Fl\u0131k sat\u0131r\u0131 olmal\u0131."), "The table needs a header row."
    LxAdd TX("Tablonun hemen alt\u0131ndaki h\u00FCcre dolu."), "The cell right below the table is not empty."
    LxAdd TX("Tablonun hemen alt\u0131ndaki sat\u0131r dolu. \u00D6nce bir sat\u0131r a\u00E7."), "The row right below the table is not empty. Insert a row first."
    LxAdd TX("Tablonun ilk sat\u0131r\u0131nda ba\u015Fl\u0131klar olmal\u0131."), "The first row of the table must hold headers."
    LxAdd "Tahmin", "Forecast"
    LxAdd "Tahmin konisi", "Forecast cone"
    LxAdd "Takvim", "Calendar"
    LxAdd TX("Takvim \u0131s\u0131 haritas\u0131"), "Calendar heatmap"
    LxAdd TX("Tam say\u0131 yaz."), "Type a whole number."
    LxAdd "Tarama bitti.", "Scan finished."
    LxAdd "Tarama durdu:", "Scan stopped:"
    LxAdd "Tarih", "Date"
    LxAdd TX("Tarih aral\u0131\u011F\u0131 olu\u015Ftur"), "Create date range"
    LxAdd TX("Tarih hiyerar\u015Fisi olu\u015Ftur"), "Create date hierarchy"
    LxAdd TX("Tarih kontrol\u00FC"), "Date check"
    LxAdd "Tarih onar", "Fix dates"
    LxAdd TX("Tarih se\u00E7ici (takvimden se\u00E7)"), "Date picker (pick from calendar)"
    LxAdd TX("Tarih s\u00FCtunu olmad\u0131\u011F\u0131 i\u00E7in k\u0131yas yap\u0131lamad\u0131."), "No comparison without a date column."
    LxAdd TX("Tarih s\u00FCtunu olmad\u0131\u011F\u0131 i\u00E7in seyir g\u00F6sterilemedi."), "No trend without a date column."
    LxAdd TX("Tarih s\u00FCtunu?"), "Date column?"
    LxAdd TX("Tarih veya ad\u0131m anla\u015F\u0131lamad\u0131."), "The date or step could not be understood."
    LxAdd TX("Tarih: ad ve i\u015F g\u00FCn\u00FC"), "Date: names and workdays"
    LxAdd "Tarih: ek", "Date: more"
    LxAdd TX("Tarihe g\u00F6re toplam"), "Total by date:"
    LxAdd TX("Ta\u015Fan diziler (BENZERS\u0130Z, F\u0130LTRE):"), "Spilling arrays (UNIQUE, FILTER):"
    LxAdd "Teknik ad", "Technical name"
    LxAdd TX("Tekrar eden de\u011Ferler ve say\u0131s\u0131"), "Repeated values and their count"
    LxAdd TX("Tekrar say\u0131s\u0131 (E\u011EERSAY)"), "Repeat count (COUNTIF)"
    LxAdd TX("Tekrarlar ve iki liste fark\u0131: Kar\u015F\u0131la\u015Ft\u0131r, E\u015Fle\u015Fme kontrol\u00FC"), "Duplicates and two-list difference: Compare, Match check"
    LxAdd TX("Telefon ay\u0131kla"), "Extract phone"
    LxAdd TX("Telefonu 10 hane olarak ay\u0131klar"), "Extracts a phone number as 10 digits"
    LxAdd "Tem", "Jul"
    LxAdd "Temel grafikler", "Basic charts"
    LxAdd TX("Temizle ve kar\u015F\u0131la\u015Ft\u0131r"), "Clean and compare"
    LxAdd "Temizleme", "Cleaning"
    LxAdd TX("Temizleme (se\u00E7im)"), "Cleaning (selection)"
    LxAdd "Termometre", "Thermometer"
    LxAdd TX("Tip veya Hesap yanl\u0131\u015Fsa buradan de\u011Fi\u015Ftir, sonra Birle\u015Ftir ve pano kur d\u00FC\u011Fmesine yeniden bas."), "If Tip or Hesap is wrong, change it here, then press Combine and build dashboard again."
    LxAdd "Tooltip, drillthrough, yer imi: nerede olsun", "Tooltip, drillthrough, bookmark: where to show"
    LxAdd "Toplam", "Total"
    LxAdd TX("Toplam form\u00FCl:"), "Total formulas:"
    LxAdd TX("Toplam i\u00E7indeki pay"), "Share of total"
    LxAdd TX("Toplam ka\u00E7 karakter olsun?"), "Total length in characters?"
    LxAdd TX("Toplam sat\u0131r\u0131"), "Total row"
    LxAdd TX("Toplam sat\u0131r\u0131: ek"), "Total row: more"
    LxAdd TX("Toplam\u0131n"), "Share of total"
    LxAdd TX("Tutars\u0131z form\u00FCl"), "Inconsistent formula"
    LxAdd TX("Tutars\u0131z form\u00FClleri se\u00E7"), "Select inconsistent formulas"
    LxAdd TX("Tutars\u0131z form\u00FClleri vurgula"), "Highlight inconsistent formulas"
    LxAdd TX("T\u00FCm de\u011Ferler listede bulundu."), "All values were found in the list."
    LxAdd TX("T\u00FCm grafikler"), "All charts"
    LxAdd TX("T\u00FCr"), "Type"
    LxAdd TX("T\u00FCrkiye il ve b\u00F6lge haritas\u0131"), "Turkey province and region map"
    LxAdd TX("T\u00FCrk\u00E7e ba\u015F harfleri b\u00FCy\u00FCk"), "Turkish title case"
    LxAdd TX("T\u00FCrk\u00E7e b\u00FCy\u00FCk harf"), "Turkish upper case"
    LxAdd TX("T\u00FCrk\u00E7e b\u00FCy\u00FCk harf (i \u2192 \u0130, \u0131 \u2192 I)"), TX("Turkish upper case (i \u2192 \u0130, \u0131 \u2192 I)")
    LxAdd TX("T\u00FCrk\u00E7e b\u00FCy\u00FCk/k\u00FC\u00E7\u00FCk harf, say\u0131y\u0131 yaz\u0131yla: Metin ve Say\u0131 men\u00FCleri"), "Turkish upper/lower case, number in words: Text and Number menus"
    LxAdd TX("T\u00FCrk\u00E7e karakter fark\u0131"), "Turkish character difference"
    LxAdd TX("T\u00FCrk\u00E7e kelime ba\u015F\u0131 b\u00FCy\u00FCk"), "Turkish title case"
    LxAdd TX("T\u00FCrk\u00E7e k\u00FC\u00E7\u00FCk harf"), "Turkish lower case"
    LxAdd TX("T\u00FCrk\u00E7e k\u00FC\u00E7\u00FCk harf (I \u2192 \u0131, \u0130 \u2192 i)"), TX("Turkish lower case (I \u2192 \u0131, \u0130 \u2192 i)")
    LxAdd TX("T\u00FCr\u00FC uymayan:"), "Wrong type:"
    LxAdd "UZUNLUK", "LEN"
    LxAdd "Uygula", "Apply"
    LxAdd TX("Uygula ve g\u00FCncelle"), "Apply and update"
    LxAdd "Uzun", "Long"
    LxAdd "Uzunluk", "Length"
    LxAdd "VAR: varyans", "VAR: variance"
    LxAdd "Varyans", "Variance"
    LxAdd "Veri kalitesi", "Data quality"
    LxAdd "Veri profili", "Data profile"
    LxAdd TX("Veri sat\u0131r\u0131 kalmad\u0131."), "No data rows left."
    LxAdd TX("Veriyi d\u00FCzelt"), "Fix data"
    LxAdd "Veriyi maskele", "Mask data"
    LxAdd TX("Virg\u00FClden sonra basamak?"), "Decimal places?"
    LxAdd TX("Virg\u00FClden sonra ka\u00E7 basamak?"), "How many decimal places?"
    LxAdd "Vurgula", "Highlight"
    LxAdd TX("Vurgular\u0131 temizle"), "Clear highlights"
    LxAdd TX("YAZIM.D\u00DCZEN\u0130"), "PROPER"
    LxAdd TX("YER\u0130NEKOY"), "SUBSTITUTE"
    LxAdd "YIL", "YEAR"
    LxAdd "YUKARIYUVARLA", "ROUNDUP"
    LxAdd "YUVARLA", "ROUND"
    LxAdd TX("Yak\u0131n bir de\u011Fer bulunamad\u0131. Do\u011Frusunu biliyorsan Yeni de\u011Fer s\u00FCtununa yaz."), "No close value found. If you know the right one, type it in the new value column."
    LxAdd TX("Yaln\u0131z Dahil s\u00FCtununda Evet olan sayfalar birle\u015Ftirilir ve panoya girer. S\u00FCtunu kontrol et, sonra Birle\u015Ftir ve pano kur d\u00FC\u011Fmesine bas."), "Only sheets with Evet in the Dahil column are combined and go into the dashboard. Check the column, then press Combine and build dashboard."
End Sub

Private Sub LxLoad7()
    LxAdd TX("Yaln\u0131z bu listede"), "Only in this list"
    LxAdd TX("Yaln\u0131z bu listede:"), "Only in this list:"
    LxAdd TX("Yaln\u0131z di\u011Fer listede"), "Only in the other list"
    LxAdd TX("Yaln\u0131z di\u011Fer listede:"), "Only in the other list:"
    LxAdd TX("Yaln\u0131z \u015Fu adlar yeni fonksiyon i\u00E7eriyor (kullan\u0131lm\u0131yorsa sorun yok):"), "Only these names use new functions (fine if unused):"
    LxAdd TX("Yaln\u0131zca panoyu yenile"), "Refresh dashboard only"
    LxAdd TX("Yard\u0131mc\u0131"), "Helper"
    LxAdd TX("Yard\u0131mc\u0131: binlik gruplar"), "Helper: thousand groups"
    LxAdd TX("Yard\u0131mc\u0131: rakam\u0131 yaz\u0131yla"), "Helper: digit in words"
    LxAdd TX("Yard\u0131mc\u0131: \u00FC\u00E7 haneyi yaz\u0131yla"), "Helper: three digits in words"
    LxAdd "Yatay eksen?", "Horizontal axis?"
    LxAdd "Yazan", "Author"
    LxAdd "Yazarak grafik iste", "Ask for a chart in words"
    LxAdd TX("Yaz\u0131"), "Text"
    LxAdd TX("Ya\u015F"), "Age"
    LxAdd TX("Ya\u015F s\u00FCtunu?"), "Age column?"
    LxAdd TX("Ya\u015F veya k\u0131dem (y\u0131l)"), "Age or tenure (years)"
    LxAdd TX("Yeni de\u011Fer"), "New value"
    LxAdd "Yeni fonksiyonlar", "New functions"
    LxAdd TX("Yeni form\u00FCller nereye yaz\u0131ls\u0131n?"), "Where should new formulas go?"
    LxAdd "Yeni grafikte drillthrough", "Drillthrough on new charts"
    LxAdd "Yeni grafikte tooltip", "Tooltip on new charts"
    LxAdd TX("Yeni s\u00FCtunun ad\u0131?"), "Name of the new column?"
    LxAdd TX("Yenilenen form\u00FCl"), "Volatile formula"
    LxAdd "Yer imi", "Bookmark"
    LxAdd TX("Yer imi a\u00E7"), "Open bookmark"
    LxAdd TX("Yer imi d\u00FC\u011Fmeleri panoda"), "Bookmark buttons on the dashboard"
    LxAdd "Yer imi kaydet", "Save bookmark"
    LxAdd "Yer imi sil", "Delete bookmark"
    LxAdd "Yer imleri nerede olsun?", "Where should bookmarks be?"
    LxAdd TX("Yerine ne yaz\u0131ls\u0131n?"), "Replace with what?"
    LxAdd "Yinelenenleri renkle vurgula", "Highlight duplicates"
    LxAdd "Yok", "None"
    LxAdd "Yorum", "Comment"
    LxAdd TX("Yorum ve notlar\u0131 listele"), "List comments and notes"
    LxAdd "Yorumlar", "Comments"
    LxAdd TX("Yo\u011Funla\u015Fma"), "Concentration"
    LxAdd TX("Yo\u011Funluk"), "Density"
    LxAdd TX("Yo\u011Funluk e\u011Frisi"), "Density curve"
    LxAdd TX("Y\u00F6netici \u00F6zeti"), "Executive summary"
    LxAdd TX("Y\u00F6netici \u00F6zeti (veriye g\u00F6re otomatik)"), "Executive summary (automatic from data)"
    LxAdd TX("Y\u00F6netim panosu"), "Management dashboard"
    LxAdd TX("Y\u00F6netim \u00F6zeti"), "Management summary"
    LxAdd TX("Y\u00FCzde de\u011Fi\u015Fim"), "Percentage change"
    LxAdd TX("Y\u00FCzde ekle veya d\u00FC\u015F"), "Add or subtract a percentage"
    LxAdd TX("Y\u00FCzde ka\u00E7 eklensin? D\u00FC\u015Fmek i\u00E7in eksi yaz."), "Add what percentage? Use minus to subtract."
    LxAdd TX("Y\u00FCzdelik s\u0131ra"), "Percentile rank"
    LxAdd TX("Y\u0131l"), "Year"
    LxAdd TX("Y\u0131l ve ay"), "Year and month"
    LxAdd TX("Y\u0131l ve \u00E7eyrek etiketi"), "Year and quarter label"
    LxAdd TX("Y\u0131lba\u015F\u0131ndan beri"), "Year to date"
    LxAdd TX("Y\u0131llara g\u00F6re"), "By year"
    LxAdd TX("Y\u0131llara g\u00F6re aylar"), "Months by year"
    LxAdd TX("Y\u0131llara g\u00F6re ayl\u0131k k\u0131yas"), "Monthly comparison by year"
    LxAdd TX("Y\u0131ll\u0131k"), "Yearly"
    LxAdd TX("Y\u0131ll\u0131k (yaln\u0131z kapanan aylar)"), "Yearly (closed months only)"
    LxAdd TX("Y\u0131ll\u0131k enflasyon y\u00FCzdesi?"), "Yearly inflation percentage?"
    LxAdd TX("Y\u0131l\u0131 ar\u015Fivle"), "Archive a year"
    LxAdd TX("Y\u0131\u011F\u0131lm\u0131\u015F alan"), "Stacked area"
    LxAdd TX("Y\u0131\u011F\u0131lm\u0131\u015F s\u00FCtun"), "Stacked column"
    LxAdd TX("Y\u0131\u011F\u0131lm\u0131\u015F \u00E7ubuk"), "Stacked bar"
    LxAdd TX("Z puan\u0131"), "Z-score"
    LxAdd "Zaman", "Time"
    LxAdd TX("Zaman? 1 = G\u00FCn, 2 = Hafta, 3 = Ay, 4 = \u00C7eyrek, 5 = Y\u0131l"), "Time? 1 = Day, 2 = Week, 3 = Month, 4 = Quarter, 5 = Year"
    LxAdd TX("Zamana yay\u0131lan kay\u0131tlar"), "Records over time"
    LxAdd TX("[a\u00E7\u0131k]"), "[open]"
    LxAdd "[gizli]", "[hidden]"
    LxAdd TX("] s\u00FCtununu ar\u0131yor ama bulamad\u0131. Kar\u015F\u0131l\u0131\u011F\u0131 olan s\u00FCtundan bir h\u00FCcre se\u00E7. Vazge\u00E7ersen bu ad\u0131m atlan\u0131r."), "] column is needed but was not found. Select a cell in the matching column. If you cancel, this step is skipped."
    LxAdd "] ve [", "] and ["
    LxAdd "ad listelendi,", "names listed,"
    LxAdd TX("ad\u0131m atland\u0131."), "steps skipped."
    LxAdd TX("ad\u0131m kaydedilecek. Senaryonun ad\u0131?"), "steps will be saved. Name of the scenario?"
    LxAdd TX("ad\u0131m \u00E7al\u0131\u015Ft\u0131."), "steps ran."
    LxAdd TX("alt\u0131nda;"), "below;"
    LxAdd TX("ana \u00F6l\u00E7\u00FCyle birlikte artan k\u00FC\u00E7\u00FCk say\u0131m"), "small count that rises with the main measure"
    LxAdd TX("ana \u00F6l\u00E7\u00FCyle birlikte gidiyor, daha yuvarlak say\u0131lar"), "moves with the main measure and uses rounder numbers"
    LxAdd TX("ana \u00F6l\u00E7\u00FCy\u00FC en iyi a\u00E7\u0131kl\u0131yor"), "explains the main measure best"
    LxAdd "ara toplam", "subtotal"
    LxAdd TX("ara toplam sat\u0131r\u0131 (Toplam, Genel toplam) hesaba kat\u0131lmad\u0131."), "subtotal rows (Total, Grand total) were left out."
    LxAdd TX("aral\u0131\u011F\u0131"), "range"
    LxAdd TX("aranacak. Bu de\u011Ferin bulundu\u011Fu listede, e\u015Fle\u015Fen s\u00FCtundan bir h\u00FCcre se\u00E7. Ba\u015Fka sayfa da olabilir."), "will be looked up. In the list that holds this value, select a cell in the matching column. It can be on another sheet."
    LxAdd TX("aranacak. E\u015Fle\u015Fen s\u00FCtundan bir h\u00FCcre se\u00E7. Ba\u015Fka sayfa da olabilir."), "will be looked up. Select a cell in the matching column. It can be on another sheet."
    LxAdd TX("az say\u0131da farkl\u0131 de\u011Fer"), "few distinct values"
    LxAdd TX("az say\u0131da tarih, her tarihte ayn\u0131 kalemler"), "few dates, same items repeat on each"
    LxAdd TX("a\u00E7\u0131ld\u0131."), "turned on."
    LxAdd TX("baz\u0131nda hedef"), "target by"
    LxAdd TX("baz\u0131nda toplam"), "total by"
    LxAdd TX("ba\u011Flant\u0131 k\u0131r\u0131ld\u0131."), "links broken."
    LxAdd TX("ba\u015Fka bir tarih s\u00FCtunu"), "another date column"
    LxAdd TX("ba\u015Flang\u0131\u00E7 kabul edildi. Biti\u015F tarihi s\u00FCtunundan bir h\u00FCcre se\u00E7."), "taken as the start. Select a cell in the end date column."
    LxAdd TX("ba\u015Fl\u0131k d\u00FCzeltildi."), "headers fixed."
    LxAdd TX("ba\u015F\u0131nda bo\u015Fluk var"), "has a leading space"
    LxAdd TX("ba\u015F\u0131nda ve sonunda bo\u015Fluk var"), "has leading and trailing spaces"
    LxAdd TX("bir kategori ve iki say\u0131 s\u00FCtunu"), "a category and two number columns"
    LxAdd TX("bir kategori ve iki tarih s\u00FCtunu"), "a category and two date columns"
    LxAdd TX("bir tarih ve iki say\u0131 s\u00FCtunu"), "a date and two number columns"
    LxAdd "birikimli", "cumulative"
    LxAdd TX("birim de\u011Fer say\u0131ld\u0131 (de\u011Fer ="), "treated as unit value (value ="
    LxAdd TX("birle\u015Ftiriliyor: grup"), "combining: group"
    LxAdd TX("birle\u015Ftirilmi\u015F alan se\u00E7ildi. \u00C7\u00F6zmek i\u00E7in Birle\u015Ftirilmi\u015Fleri \u00E7\u00F6z komutunu kullanabilirsin."), "merged areas selected. Use the Unmerge command to undo them."
    LxAdd TX("bo\u015F h\u00FCcre"), "empty cell"
    LxAdd TX("bo\u015F h\u00FCcre dolduruldu."), "empty cells filled."
    LxAdd TX("bo\u015F h\u00FCcre \u00FCstteki de\u011Ferle doldu."), "empty cells filled with the value above."
    LxAdd TX("bu haritan\u0131n b\u00F6lge adlar\u0131yla e\u015Fle\u015Fen s\u00FCtun"), "a column matching this map's region names"
    LxAdd TX("bu s\u00FCr\u00FCmde yok veya izinli de\u011Fil."), "is not available in this version or not allowed."
    LxAdd TX("da\u011F\u0131l\u0131m\u0131"), "distribution"
    LxAdd "desen", "pattern"
    LxAdd TX("de\u011Fer"), "value"
    LxAdd TX("de\u011Fer listede de\u011Fi\u015Fir. Liste ba\u015Fka dosyadaysa o dosyay\u0131 sen kaydedersin.)"), "values change in the list. If the list is in another file, save that file yourself.)"
    LxAdd TX("de\u011Fer listelendi. Sar\u0131 h\u00FCcredeki oktan se\u00E7ebilirsin."), "values listed. Pick one with the arrow in the yellow cell."
    LxAdd TX("de\u011Fer okunamad\u0131, bo\u015F say\u0131ld\u0131."), "values could not be read and were treated as empty."
    LxAdd TX("de\u011Ferin farkl\u0131 yaz\u0131mlar\u0131 birle\u015Fti."), "values with different spellings were merged."
    LxAdd TX("de\u011Fi\u015Fim"), "change"
    LxAdd TX("d\u0131\u015F ba\u011Flant\u0131 k\u0131r\u0131lacak. Bu form\u00FCller de\u011Fere d\u00F6necek ve geri al\u0131namaz. Devam edilsin mi?"), "external links will be broken. These formulas become values and this cannot be undone. Continue?"
    LxAdd TX("d\u0131\u015F ba\u011Flant\u0131l\u0131 form\u00FCl"), "formula with external link"
    LxAdd "eklendi.", "added."
    LxAdd TX("en b\u00FCy\u00FCk toplam"), "largest total"
    LxAdd TX("e\u015Flenmi\u015F"), "matched"
    LxAdd TX("e\u015Fle\u015Fmeler"), "matches"
    LxAdd TX("farkl\u0131 de\u011Fer var. En \u00E7ok 60 sayfaya b\u00F6l\u00FCn\u00FCr."), "distinct values. At most 60 sheets can be created."
    LxAdd TX("filtre uygulanamad\u0131."), "filters could not be applied."
    LxAdd TX("filtre uyguland\u0131,"), "filters applied,"
    LxAdd TX("form\u00FCl eklendi. H\u00FCcreye =OTO. yaz\u0131nca liste a\u00E7\u0131l\u0131r."), "formulas added. Type =OTO. in a cell to see the list."
    LxAdd TX("form\u00FCl her hesapta yenileniyor."), "formulas recalculate on every calculation."
    LxAdd TX("form\u00FClde sabit say\u0131 var. 0 ve 1 say\u0131lmad\u0131."), "formulas contain constant numbers. 0 and 1 are not counted."
    LxAdd TX("form\u00FCll\u00FC h\u00FCcre"), "formula cell"
    LxAdd "genel toplam", "grand total"
    LxAdd TX("ger\u00E7ekle\u015Feni ba\u015Fka bir tabloda m\u0131?"), "are the actuals in another table?"
    LxAdd TX("ge\u00E7en y\u0131l\u0131n ayn\u0131 d\u00F6nemine g\u00F6re"), "vs the same period last year"
    LxAdd TX("ge\u00E7ti;"), "passed;"
    LxAdd TX("gizli sayfa a\u00E7\u0131ld\u0131."), "hidden sheets unhidden."
    LxAdd TX("grafik Panom sayfas\u0131na eklendi."), "charts added to the Panom sheet."
    LxAdd "grafik eklenecek. Devam edilsin mi?", "charts will be added. Continue?"
    LxAdd TX("grafik veya dilimleyici kurulamad\u0131. Tablolar ve di\u011Fer grafikler haz\u0131r."), "charts or slicers could not be built. The tables and other charts are ready."
    LxAdd TX("grafi\u011Fi yok (2016 ve sonras\u0131 gerekir). Yerine \u00E7ubuk grafik eklendi."), "chart is not available (needs 2016 or later). A bar chart was added instead."
    LxAdd TX("g\u00F6re"), "vs"
    LxAdd TX("g\u00F6re de\u011Fi\u015Fim"), "change"
    LxAdd TX("g\u00F6r\u00FCnmez karakter var"), "has an invisible character"
    LxAdd TX("g\u00F6r\u00FCn\u00FCr h\u00FCcre se\u00E7ildi."), "visible cells selected."
    LxAdd TX("g\u00FCn"), "day"
    LxAdd TX("harf farkl\u0131. \u00D6nerileni kontrol et."), "letters differ. Check the suggestion."
    LxAdd TX("haritas\u0131"), "map"
    LxAdd TX("hatal\u0131 form\u00FCl"), "formula with error"
    LxAdd TX("hatal\u0131 h\u00FCcre"), "error cell"
    LxAdd TX("hatal\u0131 sat\u0131r h\u00FCcresi"), "cell in a row with errors"
    LxAdd "hesap", "calc"
    LxAdd TX("h\u00FCcre de\u011Fere \u00E7evrildi; bu h\u00FCcreler art\u0131k kendili\u011Finden g\u00FCncellenmez."), "cells converted to values; they will no longer update by themselves."
    LxAdd TX("h\u00FCcre de\u011Fi\u015Fti. Ctrl+Z ile geri alabilirsin."), "cells changed. Undo with Ctrl+Z."
    LxAdd TX("h\u00FCcre d\u00FCzeltildi"), "cells fixed"
    LxAdd TX("h\u00FCcre d\u00FCzeltildi."), "cells fixed."
    LxAdd TX("h\u00FCcre d\u00FCzeltildi. T\u00FCm sat\u0131rlar e\u015Fle\u015Fti. Ctrl+Z ile geri alabilirsin."), "cells fixed. All rows matched. Undo with Ctrl+Z."
    LxAdd TX("h\u00FCcre kurala uymuyor. Hepsi se\u00E7ildi."), "cells break the rule. All are selected."
    LxAdd TX("h\u00FCcre metin olarak kay\u0131tl\u0131 say\u0131. Say\u0131ya \u00E7evir arac\u0131n\u0131 kullanabilirsin."), "cells hold numbers stored as text. You can use the Convert to number tool."
    LxAdd TX("h\u00FCcre var. Say\u0131lar\u0131n toplam\u0131:"), "cells. Sum of the numbers:"
    LxAdd TX("h\u00FCcre yeni Excel fonksiyonu kullan\u0131yor:"), "cells use new Excel functions:"
    LxAdd TX("h\u00FCcrenin form\u00FCl\u00FC kom\u015Fular\u0131ndan farkl\u0131."), "cells have a formula that differs from their neighbours."
    LxAdd TX("h\u00FCcrenin vurgusu kald\u0131r\u0131ld\u0131."), "cells un-highlighted."
    LxAdd TX("iki kategori s\u00FCtunu"), "two category columns"
    LxAdd TX("iki say\u0131 s\u00FCtunu"), "two number columns"
    LxAdd TX("il adlar\u0131ndan olu\u015Fan s\u00FCtun"), "a column of Turkish province names"
    LxAdd TX("ile birlikte art\u0131yor; oran\u0131 g\u00F6sterildi."), "rises together with it; the ratio is shown."
    LxAdd TX("ile kar\u015F\u0131la\u015Ft\u0131r\u0131ld\u0131 (e\u015Fik gibi duruyor)."), "compared with it (looks like a threshold)."
    LxAdd TX("ile \u00E7ok yak\u0131n ilerliyor ve daha yuvarlak say\u0131lardan olu\u015Fuyor; plan ya da hedef olarak okundu."), "moves very closely with it and has rounder numbers; read as a plan or target."
    LxAdd TX("ileriye uzanan bir tarih; yakla\u015Fan ve ge\u00E7en tarihler say\u0131ld\u0131."), "is a date reaching into the future; upcoming and passed dates were counted."
    LxAdd "ileriye uzanan tarihler", "dates reaching into the future"
    LxAdd TX("ili\u015Fkisi"), "relationship"
    LxAdd TX("ili\u015Fkisi bulundu."), "relationship found."
    LxAdd TX("i\u00E7i birikimli"), "cumulative within"
    LxAdd TX("i\u00E7i pay"), "share within"
    LxAdd TX("i\u00E7i s\u0131ra"), "rank within"
    LxAdd TX("i\u00E7in ko\u015Ful:"), "condition:"
    LxAdd TX("i\u00E7in tabloda \u015Fu gerekli:"), "the table needs:"
    LxAdd TX("i\u00E7inde fazladan bo\u015Fluk var"), "has extra spaces inside"
    LxAdd TX("kadar\u0131)."), "of the total)."
    LxAdd TX("kapand\u0131."), "turned off."
    LxAdd TX("kategori s\u00FCtunu"), "category column"
    LxAdd TX("kategori ve tarih s\u00FCtunu"), "a category and a date column"
    LxAdd "kaydedildi.", "saved."
    LxAdd TX("kay\u0131t tarihi (ya\u015F hesab\u0131)"), "record date (age)"
    LxAdd TX("kay\u0131t)."), "records)."
End Sub

Private Sub LxLoad8()
    LxAdd TX("kay\u0131t."), "records."
    LxAdd TX("kay\u0131tlar\u0131n tarihi"), "date of the records"
    LxAdd TX("kesirli birim de\u011Fer (de\u011Fer = miktar \u00D7 birim)"), TX("decimal unit value (value = quantity \u00D7 unit)")
    LxAdd TX("kesirli, dar da\u011F\u0131l\u0131ml\u0131 \u00F6l\u00E7\u00FCm (ortalamas\u0131 al\u0131n\u0131r)"), "decimal measurement with a narrow spread (averaged)"
    LxAdd "kesirli:", "fractional:"
    LxAdd TX("kilitli h\u00FCcre"), "locked cell"
    LxAdd TX("kilitsiz h\u00FCcre"), "unlocked cell"
    LxAdd TX("kontrol edilecek. Kar\u015F\u0131la\u015Ft\u0131r\u0131lacak listede, e\u015Fle\u015Fen s\u00FCtundan bir h\u00FCcre se\u00E7. Ba\u015Fka sayfa da olabilir."), "will be checked. In the list to compare with, select a cell in the matching column. It can be on another sheet."
    LxAdd TX("ko\u015Fullu bi\u00E7imli h\u00FCcre"), "cell with conditional format"
    LxAdd TX("k\u00F6pr\u00FC listelendi."), "hyperlinks listed."
    LxAdd TX("k\u00FCp yenilendi."), "cubes refreshed."
    LxAdd TX("k\u0131r\u0131l\u0131m\u0131"), "breakdown"
    LxAdd TX("k\u0131yas"), "comparison"
    LxAdd TX("miktar baz\u0131 sat\u0131rlarda bunun alt\u0131nda"), "quantity falls below it in some rows"
    LxAdd TX("miktar \u00D7 birim ile ayn\u0131"), TX("equals quantity \u00D7 unit")
    LxAdd TX("neredeyse her sat\u0131rda farkl\u0131"), "different on almost every row"
    LxAdd "okunuyor:", "reading:"
    LxAdd TX("onay kutusu eklendi. H\u00FCcre de\u011Feri i\u015Faretliyse DO\u011ERU, de\u011Filse YANLI\u015E olur."), "checkboxes added. The cell is TRUE when ticked, FALSE otherwise."
    LxAdd "oran ya da puan gibi", "looks like a rate or score"
    LxAdd "ortalama", "average"
    LxAdd TX("ortalamas\u0131"), "average"
    LxAdd TX("otomatik okumada ana \u00F6l\u00E7\u00FC"), "main measure in automatic reading"
    LxAdd "otomatik okumada miktar", "quantity in automatic reading"
    LxAdd "pano kuruluyor: grup", "building dashboard: group"
    LxAdd TX("pay\u0131,"), "share,"
    LxAdd "puan", "pts"
    LxAdd TX("sabit de\u011Ferli h\u00FCcre"), "constant cell"
    LxAdd TX("sat\u0131r"), "row"
    LxAdd TX("sat\u0131r e\u015Fle\u015Fmedi. E\u015Fle\u015Fme kontrol\u00FCn\u00FC \u00E7al\u0131\u015Ft\u0131rabilirsin."), "rows did not match. You can run the match check."
    LxAdd TX("sat\u0131r e\u015Fle\u015Fmedi. Nedenini g\u00F6rmek i\u00E7in anahtar s\u00FCtunda D\u00DC\u015EEYARA ile e\u015Fle\u015Fme kontrol\u00FCn\u00FC kullan."), "rows did not match. To see why, run the match check on the key column."
    LxAdd TX("sat\u0131r e\u015Fle\u015Fti. Sonu\u00E7 de\u011Fer olarak yaz\u0131ld\u0131, kaynak de\u011Fi\u015Firse yeniden \u00E7al\u0131\u015Ft\u0131r."), "rows matched. The result was written as values; run again if the source changes."
    LxAdd TX("sat\u0131r h\u00E2l\u00E2 e\u015Fle\u015Fmiyor. Eslesme_Raporu sayfas\u0131na bak. Ctrl+Z ile geri alabilirsin."), "rows still do not match. See the Eslesme_Raporu sheet. Undo with Ctrl+Z."
    LxAdd TX("sat\u0131r listede e\u015Fle\u015Fmedi:"), "rows did not match in the list:"
    LxAdd TX("sat\u0131r ortalamas\u0131"), "row average"
    LxAdd TX("sat\u0131r sayfalara yaz\u0131lmad\u0131."), "rows were not written to sheets."
    LxAdd TX("sat\u0131r var. Resim say\u0131s\u0131 \u00E7oksa dosya b\u00FCy\u00FCr ve yava\u015Flar. \u0130lk 500 sat\u0131r i\u00E7in devam edilsin mi?"), "rows. Many pictures make the file large and slow. Continue for the first 500 rows?"
    LxAdd TX("sat\u0131r yaz\u0131ld\u0131."), "rows written."
    LxAdd TX("sat\u0131r)."), "rows)."
    LxAdd TX("sat\u0131r."), "rows."
    LxAdd TX("sat\u0131r. Ayn\u0131 ba\u015Fl\u0131klar tek s\u00FCtunda topland\u0131."), "rows. Same headers were combined into one column."
    LxAdd TX("sat\u0131rda hata \u00E7\u0131kt\u0131. S\u00FCtundaki de\u011Ferleri kontrol et. Ctrl+Z ile geri alabilirsin."), "rows gave an error. Check the values in the column. Undo with Ctrl+Z."
    LxAdd TX("sat\u0131rda kal\u0131p bulundu."), "rows matched the pattern."
    LxAdd TX("sat\u0131rl\u0131k fark\u0131 \u015Fimdi d\u00FCzelt."), "rows of difference: fix now."
    LxAdd TX("sayfa birle\u015Fti,"), "sheets combined,"
    LxAdd TX("sayfa olu\u015Fturulacak. Devam edilsin mi?"), "sheets will be created. Continue?"
    LxAdd TX("sayfa olu\u015Fturuldu."), "sheets created."
    LxAdd TX("sayfa se\u00E7ilmedi."), "sheets not selected."
    LxAdd TX("say\u0131"), "number"
    LxAdd TX("say\u0131 s\u00FCtunu"), "number column"
    LxAdd TX("say\u0131s\u0131"), "count"
    LxAdd TX("se\u00E7ildi."), "selected."
    LxAdd "silindi.", "deleted."
    LxAdd TX("silinsin mi? Bu i\u015Flem Ctrl+Z ile geri al\u0131namaz."), "be deleted? This cannot be undone with Ctrl+Z."
    LxAdd TX("sonunda bo\u015Fluk var"), "has a trailing space"
    LxAdd TX("s\u00FCtun"), "column"
    LxAdd TX("s\u00FCtun getirildi, b\u00FCt\u00FCn sat\u0131rlar e\u015Fle\u015Fti."), "columns brought in, all rows matched."
    LxAdd TX("s\u00FCtun getirildi."), "columns brought in."
    LxAdd TX("s\u00FCtunu"), "column"
    LxAdd TX("s\u00FCtunu bu grupta yok, filtre atland\u0131."), "column is not in this group, filter skipped."
    LxAdd TX("s\u00FCtunu bulunamad\u0131, ad\u0131m atland\u0131."), "column not found, step skipped."
    LxAdd TX("s\u00FCtunu tarih olarak okunamad\u0131 (metin olabilir). \u00D6zet tarihsiz kuruldu; \u00F6nce Tarih: d\u00FCzelt komutunu dene."), "column could not be read as dates (it may be text). The summary was built without dates; try the Fix dates command first."
    LxAdd TX("s\u00FCzgeci hari\u00E7)"), "filter excluded)"
    LxAdd TX("s\u0131f\u0131r"), "at zero"
    LxAdd TX("s\u0131f\u0131r olan"), "at zero"
    LxAdd TX("s\u0131f\u0131r veya alt\u0131"), "at or below zero"
    LxAdd TX("s\u0131f\u0131r;"), "zero;"
    LxAdd TX("s\u0131ralamas\u0131"), "ranking"
    LxAdd TX("tablo birle\u015Fti,"), "tables combined,"
    LxAdd TX("tam say\u0131,"), "whole numbers,"
    LxAdd TX("tam say\u0131, ana \u00F6l\u00E7\u00FCden \u00E7ok k\u00FC\u00E7\u00FCk"), "whole numbers, much smaller than the main measure"
    LxAdd TX("tam say\u0131, toplanabilir"), "whole numbers, can be added up"
    LxAdd "tanesi bozuk.", "are broken."
    LxAdd TX("taran\u0131yor:"), "scanning:"
    LxAdd TX("tarih s\u00FCtunu"), "date column"
    LxAdd TX("tarih ve kategori s\u00FCtunu"), "a date and a category column"
    LxAdd TX("ta\u015Fan dizi"), "spilling array"
    LxAdd TX("tekrars\u0131z"), "unique"
    LxAdd "temizleniyor:", "cleaning:"
    LxAdd "toplam", "total"
    LxAdd "toplam (", "total ("
    LxAdd TX("toplam\u0131 ana \u00F6l\u00E7\u00FCye yak\u0131n"), "total close to the main measure"
    LxAdd TX("toplam\u0131n"), ""
    LxAdd TX("veri do\u011Frulamal\u0131 h\u00FCcre"), "cell with data validation"
    LxAdd TX("virg\u00FCl"), "comma"
    LxAdd TX("vurguland\u0131. Kald\u0131rmak i\u00E7in Vurgular\u0131 temizle komutunu kullan."), "highlighted. Use Clear highlights to remove."
    LxAdd TX("yaz\u0131ld\u0131. Geri almak i\u00E7in Ctrl+Z."), "written. Undo with Ctrl+Z."
    LxAdd TX("ya\u015F s\u00FCtunu"), "age column"
    LxAdd TX("yeni de\u011Fer kabul edildi. Eski de\u011Ferin s\u00FCtunundan bir h\u00FCcre se\u00E7."), "taken as the new value. Select a cell in the old value column."
    LxAdd "yok)", "missing)"
    LxAdd "yok.", "none."
    LxAdd "yorum ve not listelendi.", "comments and notes listed."
    LxAdd TX("y\u0131l"), "year"
    LxAdd TX("y\u0131l kabul edildi. Ay s\u00FCtunundan bir h\u00FCcre se\u00E7."), "taken as the year. Select a cell in the month column."
    LxAdd TX("{h} (B\u00DCY\u00DCK)"), "{h} (UPPER)"
    LxAdd TX("{h} (a\u015Fa\u011F\u0131)"), "{h} (down)"
    LxAdd TX("{h} (de\u011Fi\u015Fmi\u015F)"), "{h} (replaced)"
    LxAdd TX("{h} (d\u00FCzg\u00FCn)"), "{h} (proper)"
    LxAdd TX("{h} (k\u00FC\u00E7\u00FCk)"), "{h} (lower)"
    LxAdd "{h} (maskeli)", "{h} (masked)"
    LxAdd TX("{h} (onar\u0131lm\u0131\u015F)"), "{h} (repaired)"
    LxAdd TX("{h} (say\u0131)"), "{h} (number)"
    LxAdd TX("{h} (s\u0131f\u0131rl\u0131)"), "{h} (zero-padded)"
    LxAdd "{h} (taban)", "{h} (floor)"
    LxAdd "{h} (tarih)", "{h} (date)"
    LxAdd "{h} (tavan)", "{h} (ceiling)"
    LxAdd "{h} (temiz)", "{h} (clean)"
    LxAdd TX("{h} (yaz\u0131yla)"), "{h} (in words)"
    LxAdd TX("{h} (yukar\u0131)"), "{h} (up)"
    LxAdd TX("{h} (yuvarlanm\u0131\u015F)"), "{h} (rounded)"
    LxAdd TX("{h} (\u00E7evrilmi\u015F)"), "{h} (converted)"
    LxAdd "{h} +{n} ay", "{h} +{n} months"
    LxAdd TX("{h} +{n} i\u015F g\u00FCn\u00FC"), "{h} +{n} workdays"
    LxAdd "{h} KDV dahil", "{h} incl. VAT"
    LxAdd TX("{h} KDV hari\u00E7"), "{h} excl. VAT"
    LxAdd TX("{h} aral\u0131kta m\u0131"), "{h} in range?"
    LxAdd TX("{h} aral\u0131\u011F\u0131"), "{h} band"
    LxAdd TX("{h} aras\u0131"), "{h} between"
    LxAdd "{h} ay", "{h} month"
    LxAdd TX("{h} ay ad\u0131"), "{h} month name"
    LxAdd TX("{h} ay ba\u015F\u0131"), "{h} month start"
    LxAdd "{h} ay sonu", "{h} month end"
    LxAdd TX("{h} ayk\u0131r\u0131 m\u0131"), "{h} outlier?"
    LxAdd TX("{h} bo\u015F mu"), "{h} empty?"
    LxAdd TX("{h} c\u00FCmle d\u00FCzeni"), "{h} sentence case"
    LxAdd "{h} e-posta", "{h} e-mail"
    LxAdd TX("{h} eklenmi\u015F"), "{h} added"
    LxAdd TX("{h} en b\u00FCy\u00FC\u011Fe oran"), "{h} ratio to max"
    LxAdd "{h} fark", "{h} difference"
    LxAdd TX("{h} g\u00FCn"), "{h} day"
    LxAdd TX("{h} g\u00FCn ad\u0131"), "{h} day name"
    LxAdd "{h} hafta", "{h} week"
    LxAdd TX("{h} haftan\u0131n g\u00FCn\u00FC"), "{h} weekday"
    LxAdd "{h} ilk kelime", "{h} first word"
    LxAdd "{h} ilk {n}", "{h} first {n}"
    LxAdd TX("{h} i\u00E7eriyor mu"), "{h} contains?"
    LxAdd "{h} kalan", "{h} remainder"
    LxAdd TX("{h} karek\u00F6k"), "{h} square root"
    LxAdd TX("{h} kay\u0131t say\u0131s\u0131"), "{h} record count"
    LxAdd TX("{h} kelime say\u0131s\u0131"), "{h} word count"
    LxAdd "{h} kontrol", "{h} check"
    LxAdd "{h} konum", "{h} position"
    LxAdd "{h} mutlak", "{h} absolute"
    LxAdd TX("{h} par\u00E7a"), "{h} part"
    LxAdd TX("{h} pay\u0131"), "{h} share"
    LxAdd TX("{h} say\u0131"), "{h} number"
    LxAdd TX("{h} say\u0131 m\u0131"), "{h} is number?"
    LxAdd "{h} son kelime", "{h} last word"
    LxAdd "{h} son {n}", "{h} last {n}"
    LxAdd TX("{h} sonras\u0131"), "{h} after"
    LxAdd TX("{h} s\u0131ras\u0131"), "{h} rank"
    LxAdd "{h} taksit", "{h} instalment"
    LxAdd "{h} tam", "{h} integer"
    LxAdd TX("{h} tekrar say\u0131s\u0131"), "{h} repeat count"
    LxAdd "{h} telefon", "{h} phone"
    LxAdd "{h} uzunluk", "{h} length"
    LxAdd TX("{h} y\u00FCzdelik"), "{h} percentile"
    LxAdd TX("{h} y\u0131l"), "{h} year"
    LxAdd TX("{h} y\u0131l-ay"), "{h} year-month"
    LxAdd TX("{h} z puan\u0131"), "{h} z-score"
    LxAdd TX("{h} \u00E7eyrek"), "{h} quarter"
    LxAdd TX("{h} \u00E7eyrek etiketi"), "{h} quarter label"
    LxAdd TX("{h} \u00F6l\u00E7ekli"), "{h} scaled"
    LxAdd TX("{h} \u00F6ncesi"), "{h} before"
    LxAdd TX("{h} \u00FCss\u00FC {n}"), "{h} to the power {n}"
    LxAdd TX("{h} \u00FCzerinden ge\u00E7en g\u00FCn"), "{h} days since"
    LxAdd TX("\u00B7 birim:"), TX("\u00B7 unit:")
    LxAdd TX("\u00B7 de\u011Fer:"), TX("\u00B7 value:")
    LxAdd TX("\u00B7 e\u015Fik:"), TX("\u00B7 threshold:")
    LxAdd TX("\u00B7 e\u015Fitli\u011Fi ba\u015Fl\u0131k bozdu"), TX("\u00B7 header hint broke the tie")
    LxAdd TX("\u00B7 ileri tarih:"), TX("\u00B7 future date:")
    LxAdd TX("\u00B7 kay\u0131t tarihi:"), TX("\u00B7 record date:")
    LxAdd TX("\u00B7 k\u0131r\u0131l\u0131m:"), TX("\u00B7 breakdown:")
    LxAdd TX("\u00B7 miktar:"), TX("\u00B7 quantity:")
    LxAdd TX("\u00B7 rapor tarihi:"), TX("\u00B7 report date:")
    LxAdd TX("\u00B7 tarih:"), TX("\u00B7 date:")
    LxAdd TX("\u00B7 \u00F6l\u00E7\u00FC:"), TX("\u00B7 measure:")
    LxAdd TX("\u00C7APRAZARA"), "XLOOKUP"
    LxAdd TX("\u00C7OKETOPLA: ko\u015Fullu toplam"), "SUMIFS: conditional sum"
    LxAdd TX("\u00C7OKE\u011EERORTALAMA: ko\u015Fullu ortalama"), "AVERAGEIFS: conditional average"
    LxAdd TX("\u00C7OKE\u011EERSAY: ko\u015Fullu say\u0131m"), "COUNTIFS: conditional count"
End Sub

Private Sub LxLoad9()
    LxAdd TX("\u00C7apraz \u00F6zet tablo"), "Cross summary table"
    LxAdd TX("\u00C7ar"), "Wed"
    LxAdd TX("\u00C7eyrek"), "Quarter"
    LxAdd TX("\u00C7eyrekler a\u00E7\u0131kl\u0131\u011F\u0131na g\u00F6re ayk\u0131r\u0131 de\u011Fer"), "Outlier by interquartile range"
    LxAdd TX("\u00C7eyreklik"), "Quarterly"
    LxAdd TX("\u00C7eyreklik (yaln\u0131z kapanan aylar)"), "Quarterly (closed months only)"
    LxAdd TX("\u00C7ift y\u00F6nl\u00FC \u00E7ubuk"), "Butterfly bar"
    LxAdd TX("\u00C7izgi"), "Line"
    LxAdd TX("\u00C7izgi ve alan"), "Line and area"
    LxAdd TX("\u00C7izgili da\u011F\u0131l\u0131m"), "Scatter with lines"
    LxAdd TX("\u00C7ok fazla s\u00FCtun oldu\u011Fu i\u00E7in ilk 20.000 grafik listelendi. Ara kutusuna yaz, Enter'a bas."), "There are many columns, so the first 20,000 charts are listed. Type in the search box and press Enter."
    LxAdd TX("\u00C7ok gizli"), "Very hidden"
    LxAdd TX("\u00C7ok seri \u00E7izgi"), "Multi-series line"
    LxAdd TX("\u00C7oklu arama"), "Multi lookup"
    LxAdd TX("\u00C7ubuk"), "Bar"
    LxAdd TX("\u00C7\u0131kar\u0131lan toplam sat\u0131r\u0131"), "Total rows removed"
    LxAdd TX("\u00C7\u0131kt\u0131 yeri: sa\u011Fa veya ayr\u0131 sayfa"), "Output place: to the right or a new sheet"
    LxAdd TX("\u00D6l\u00E7\u00FC"), "Measure"
    LxAdd TX("\u00D6l\u00E7\u00FCt ne olsun?"), "What should the criterion be?"
    LxAdd TX("\u00D6nce Dosyalar\u0131 tara d\u00FC\u011Fmesini kullan."), "Use the Scan files button first."
    LxAdd TX("\u00D6nce Panom sayfas\u0131na bir grafik ekle."), "First add a chart to the Panom sheet."
    LxAdd TX("\u00D6nce Panom sayfas\u0131na grafik ekle."), "First add charts to the Panom sheet."
    LxAdd TX("\u00D6nce bir \u00E7al\u0131\u015Fma sayfas\u0131 a\u00E7."), "Open a worksheet first."
    LxAdd TX("\u00D6nce birle\u015Ftirme yap\u0131lmal\u0131."), "Combine first."
    LxAdd TX("\u00D6nce filtre panelini kur."), "First build the filter panel."
    LxAdd TX("\u00D6nce listeden bir alan sat\u0131r\u0131 se\u00E7."), "First select a field row in the list."
    LxAdd TX("\u00D6nce panoya grafik ekle."), "First add charts to the dashboard."
    LxAdd TX("\u00D6nce tablonun bulundu\u011Fu sayfay\u0131 a\u00E7."), "Open the sheet with the table first."
    LxAdd TX("\u00D6nce tablonun i\u00E7inde bir h\u00FCcre se\u00E7."), "Select a cell inside the table first."
    LxAdd TX("\u00D6nce ve sonra oku"), "Before and after arrow"
    LxAdd TX("\u00D6nce veri tablosunda bir h\u00FCcreye t\u0131kla."), "First click a cell in the data table."
    LxAdd TX("\u00D6nceki"), "Previous"
    LxAdd TX("\u00D6nceki aya"), "the previous month"
    LxAdd TX("\u00D6nceki aya g\u00F6re"), "vs the previous month"
    LxAdd TX("\u00D6nceki d\u00F6neme g\u00F6re"), "vs previous period"
    LxAdd TX("\u00D6nceki g\u00FCne"), "the previous day"
    LxAdd TX("\u00D6nceki haftaya"), "the previous week"
    LxAdd TX("\u00D6nceki sat\u0131rdan fark"), "Difference from previous row"
    LxAdd TX("\u00D6nc\u00FClleri izle"), "Trace precedents"
    LxAdd TX("\u00D6rnek"), "Example"
    LxAdd TX("\u00D6rnek: ##-??"), "Example: ##-??"
    LxAdd TX("\u00D6rnek: Ege, >100, <>0, Ege* (Ege ile ba\u015Flayan)"), "Example: Ege, >100, <>0, Ege* (starts with Ege)"
    LxAdd TX("\u00D6rnek: Ege:Bat\u0131;Marmara:Kuzey"), "Example: Ege:West;Marmara:North"
    LxAdd TX("\u00D6rnek: ["), "Example: ["
    LxAdd TX("\u00D6rnek: barkod, bo\u015F sat\u0131r, d\u00FC\u015Feyara, pasta, gantt"), "Example: barcode, empty row, vlookup, pie, gantt"
    LxAdd TX("\u00D6rnek: b\u00F6lge baz\u0131nda sat\u0131\u015F, y\u0131llara g\u00F6re ciro, 2024 ayl\u0131k adet, Marmara kanal pay\u0131"), "Example: sales by region, revenue by year, 2024 monthly units, Marmara channel share"
    LxAdd TX("\u00D6zet"), "Summary"
    LxAdd TX("\u00D6zet tablo"), "Summary table"
    LxAdd TX("\u00D6zet ve d\u00F6n\u00FC\u015Ft\u00FCrme"), "Summarise and reshape"
    LxAdd TX("\u00DCretim panosu"), "Production dashboard"
    LxAdd TX("\u00DCs?"), "Exponent?"
    LxAdd TX("\u00DCst"), "Top"
    LxAdd TX("\u00DCst s\u0131n\u0131r"), "Upper bound"
    LxAdd TX("\u00DC\u00E7\u00FCnc\u00FC s\u00FCtun da eklensin mi?"), "Add a third column too?"
    LxAdd TX("\u00DC\u00E7\u00FCnc\u00FC s\u00FCtundan bir h\u00FCcre se\u00E7."), "Select a cell in the third column."
    LxAdd TX("\u00F6nceki rapor tarihine g\u00F6re"), "vs the previous report date"
    LxAdd TX("\u00F6zeti"), "summary"
    LxAdd TX("\u0130ki de\u011Fer aras\u0131nda m\u0131"), "Between two values"
    LxAdd TX("\u0130ki i\u015Faret aras\u0131ndaki metin"), "Text between two markers"
    LxAdd TX("\u0130ki i\u015Faret aras\u0131n\u0131 al"), "Text between two markers"
    LxAdd TX("\u0130ki listeyi kar\u015F\u0131la\u015Ft\u0131r"), "Compare two lists"
    LxAdd TX("\u0130ki s\u00FCtun ayn\u0131 listede olmal\u0131."), "Both columns must be in the same list."
    LxAdd TX("\u0130ki s\u00FCtun ayn\u0131 m\u0131 (\u00D6ZDE\u015E)"), "Are two columns the same (EXACT)"
    LxAdd TX("\u0130ki s\u00FCtun: topla, \u00E7\u0131kar, \u00E7arp, b\u00F6l"), "Two columns: add, subtract, multiply, divide"
    LxAdd TX("\u0130kili kar\u015F\u0131la\u015Ft\u0131rma"), "Side-by-side comparison"
    LxAdd TX("\u0130kinci bir ko\u015Ful eklensin mi?"), "Add a second condition?"
    LxAdd TX("\u0130kinci ko\u015Fulun s\u00FCtunundan bir h\u00FCcre se\u00E7."), "Select a cell in the second condition's column."
    LxAdd TX("\u0130kinci s\u00FCtundan bir h\u00FCcre se\u00E7."), "Select a cell in the second column."
    LxAdd TX("\u0130kisinde de"), "In both"
    LxAdd TX("\u0130kisinde de:"), "In both:"
    LxAdd TX("\u0130l kabarc\u0131k haritas\u0131"), "Province bubble map"
    LxAdd TX("\u0130leri tarih (yakla\u015Fan / ge\u00E7en)?"), "Future date (upcoming / passed)?"
    LxAdd TX("\u0130lerleme halkas\u0131"), "Progress ring"
    LxAdd TX("\u0130lerleme \u00E7ubu\u011Fu"), "Progress bar"
    LxAdd TX("\u0130li\u015Fki"), "Relationship"
    LxAdd TX("\u0130lk 10 s\u0131ralamas\u0131"), "Top 10 ranking"
    LxAdd TX("\u0130lk 2.000 de\u011Fer listelendi, di\u011Ferlerini elle yazabilirsin."), "The first 2,000 values are listed; you can type others by hand."
    LxAdd TX("\u0130lk 25 sonu\u00E7 g\u00F6steriliyor."), "Showing the first 25 results."
    LxAdd TX("\u0130lk g\u00F6r\u00FCld\u00FC\u011F\u00FC yer"), "First seen at"
    LxAdd TX("\u0130lk kelime"), "First word"
    LxAdd TX("\u0130nsan kaynaklar\u0131"), "Human resources"
    LxAdd TX("\u0130nsan kaynaklar\u0131 panosu"), "HR dashboard"
    LxAdd TX("\u0130nsan kaynaklar\u0131 raporu"), "HR report"
    LxAdd TX("\u0130ptal: Hi\u00E7bir \u015Feyi de\u011Fi\u015Ftirme."), "Cancel: change nothing."
    LxAdd TX("\u0130spanya haritas\u0131"), "Spain map"
    LxAdd TX("\u0130statistik sat\u0131r\u0131"), "Statistics row"
    LxAdd TX("\u0130talya haritas\u0131"), "Italy map"
    LxAdd TX("\u0130yile\u015Fme oran\u0131"), "Improvement rate"
    LxAdd TX("\u0130yile\u015Fme oran\u0131 = (enflasyonlu ge\u00E7en y\u0131l - bu y\u0131l) / enflasyonlu ge\u00E7en y\u0131l. Girdiler de\u011Fer, hesaplar form\u00FCld\u00FCr. \u00C7eyrek ve y\u0131lda yaln\u0131z ger\u00E7ekle\u015Feni olan aylar k\u0131yaslan\u0131r."), "Improvement rate = (last year with inflation - this year) / last year with inflation. Inputs are values, calculations are formulas. Quarters and years compare only months with actuals."
    LxAdd TX("\u0130yile\u015Fme tutar\u0131"), "Improvement amount"
    LxAdd TX("\u0130z oklar\u0131n\u0131 temizle"), "Remove trace arrows"
    LxAdd TX("\u0130\u00E7erik"), "Content"
    LxAdd TX("\u0130\u00E7inde sabit say\u0131 olan form\u00FCller"), "Formulas with hard-coded numbers"
    LxAdd TX("\u0130\u00E7indekiler"), "Contents"
    LxAdd TX("\u0130\u015EG\u00DCN\u00DC: i\u015F g\u00FCn\u00FC ekle"), "WORKDAY: add working days"
    LxAdd TX("\u0130\u015F g\u00FCn\u00FC"), "Working day"
    LxAdd TX("\u0130\u015F veya g\u00F6rev s\u00FCtunu?"), "Task column?"
    LxAdd TX("\u0130\u015Faret?"), "Marker?"
    LxAdd TX("\u0130\u015Faretli \u00E7izgi"), "Line with markers"
    LxAdd TX("\u0130\u015Faretten sonras\u0131"), "Text after marker"
    LxAdd TX("\u0130\u015Faretten \u00F6ncesi"), "Text before marker"
    LxAdd TX("\u0130\u015Flem + - * / olmal\u0131."), "The operation must be + - * /."
    LxAdd TX("\u0130\u015Flem durdu:"), "Stopped:"
    LxAdd TX("\u0130\u015Flem? + - * /"), "Operation? + - * /"
    LxAdd TX("\u0130\u015Flev"), "Function"
    LxAdd TX("\u015Eablon ve rapor"), "Template and report"
    LxAdd TX("\u015Eablondan kur"), "Build from template"
    LxAdd TX("\u015Eablondan kur (haz\u0131r dashboard \u015Fablonu)"), "Build from template (ready dashboard template)"
    LxAdd TX("\u015Eelale"), "Waterfall"
    LxAdd TX("\u015Eu an:"), "Now:"
    LxAdd TX("\u015Eub"), "Feb"
End Sub

Public Sub LxBuild()
    LxNew
    LxLoad1
    LxLoad2
    LxLoad3
    LxLoad4
    LxLoad5
    LxLoad6
    LxLoad7
    LxLoad8
    LxLoad9
End Sub

' ---------- Ortak yardimcilar ----------
Private Function ArsFS() As String
    ArsFS = ChrW(31)
End Function


Private Function ArsRS() As String
    ArsRS = ChrW(30)
End Function


Private Function ArsNow() As String
    ArsNow = Format$(Now, "yyyy-mm-dd hh:nn:ss")
End Function


' Sozluk: Excel'de Scripting.Dictionary (ikili karsilastirma); yoksa Collection, anahtar onaltilik yazilir (Collection buyuk/kucuk harf ayirmaz)
Private Function ArsMapNew() As Object
    Dim d As Object
    On Error Resume Next
    Set d = CreateObject("Scripting.Dictionary")
    If Err.Number = 0 And Not d Is Nothing Then
        d.CompareMode = 0
        Set ArsMapNew = d
    Else
        Err.Clear
        Set ArsMapNew = New Collection
    End If
    On Error GoTo 0
End Function


Private Function ArsMapKey(ByVal k As String) As String
    Dim i As Long, a() As String
    If Len(k) = 0 Then
        ArsMapKey = "k"
        Exit Function
    End If
    ReDim a(1 To Len(k))
    For i = 1 To Len(k)
        a(i) = Right$("000" & Hex$(AscW(Mid$(k, i, 1)) And &HFFFF&), 4)
    Next i
    ArsMapKey = "k" & Join(a, "")
End Function


Private Function ArsMapHas(ByVal m As Object, ByVal k As String) As Boolean
    Dim v As Variant
    If TypeName(m) = "Dictionary" Then
        ArsMapHas = m.Exists(k)
    Else
        On Error Resume Next
        v = m(ArsMapKey(k))
        ArsMapHas = (Err.Number = 0)
        Err.Clear
        On Error GoTo 0
    End If
End Function


Private Function ArsMapGet(ByVal m As Object, ByVal k As String) As Variant
    If TypeName(m) = "Dictionary" Then
        ArsMapGet = m(k)
    Else
        ArsMapGet = m(ArsMapKey(k))
    End If
End Function


Private Sub ArsMapSet(ByVal m As Object, ByVal k As String, ByVal v As Variant)
    If TypeName(m) = "Dictionary" Then
        m(k) = v
    Else
        If ArsMapHas(m, k) Then m.Remove ArsMapKey(k)
        m.Add v, ArsMapKey(k)
    End If
End Sub


' Kararli birlestirme siralamasi; karsilastirma kod birimi sirasiyla (JS ve SQLite ile ayni)
Private Sub ArsSortIdx(ByRef keys() As String, ByRef idx() As Long, ByVal n As Long)
    Dim tmp() As Long, w As Long, lo As Long, md As Long, hi As Long, i As Long, j As Long, k As Long
    If n < 2 Then Exit Sub
    ReDim tmp(1 To n)
    w = 1
    Do While w < n
        lo = 1
        Do While lo <= n
            md = lo + w - 1
            If md > n Then md = n
            hi = lo + 2 * w - 1
            If hi > n Then hi = n
            i = lo
            j = md + 1
            k = lo
            Do While i <= md And j <= hi
                If keys(idx(j)) < keys(idx(i)) Then
                    tmp(k) = idx(j)
                    j = j + 1
                Else
                    tmp(k) = idx(i)
                    i = i + 1
                End If
                k = k + 1
            Loop
            Do While i <= md
                tmp(k) = idx(i)
                i = i + 1
                k = k + 1
            Loop
            Do While j <= hi
                tmp(k) = idx(j)
                j = j + 1
                k = k + 1
            Loop
            lo = lo + 2 * w
        Loop
        For i = 1 To n
            idx(i) = tmp(i)
        Next i
        w = w * 2
    Loop
End Sub


Private Sub ArsIdxFill(ByRef a() As Long, ByVal n As Long)
    Dim i As Long
    ReDim a(1 To IIf(n < 1, 1, n))
    For i = 1 To n
        a(i) = i
    Next i
End Sub


' Degerden yil: 1900-2099 arasi dort hane, oncesi ve sonrasi rakam degil (JS: /(?:^|\D)((?:19|20)\d\d)(?!\d)/)
Private Function ArsYearOf(ByVal v As String) As Variant
    Dim i As Long, n As Long, ok As Boolean, k As Long, c As String
    ArsYearOf = Null
    n = Len(v)
    For i = 1 To n - 3
        ok = True
        For k = 0 To 3
            c = Mid$(v, i + k, 1)
            If c < "0" Or c > "9" Then
                ok = False
                Exit For
            End If
        Next k
        If ok And i > 1 Then
            c = Mid$(v, i - 1, 1)
            If c >= "0" And c <= "9" Then ok = False
        End If
        If ok And i + 4 <= n Then
            c = Mid$(v, i + 4, 1)
            If c >= "0" And c <= "9" Then ok = False
        End If
        If ok Then
            c = Mid$(v, i, 2)
            If c = "19" Or c = "20" Then
                ArsYearOf = CLng(Mid$(v, i, 4))
                Exit Function
            End If
        End If
    Next i
End Function


' Satirin yili: ada gore sirali alanlardan yil veren ilki (anahtar zaten sirali)
Private Function ArsKeyYear(ByVal rk As String) As Variant
    Dim p As Variant, i As Long, q As Long, y As Variant
    ArsKeyYear = Null
    If Len(rk) = 0 Then Exit Function
    p = Split(rk, ArsRS())
    For i = 0 To UBound(p)
        q = InStr(p(i), ArsFS())
        y = ArsYearOf(Mid$(p(i), q + 1))
        If Not IsNull(y) Then
            ArsKeyYear = y
            Exit Function
        End If
    Next i
End Function


Private Function ArsKeyVal(ByVal rk As String, ByVal f As String) As String
    Dim s As String, k As String, a As Long, b As Long
    s = ArsRS() & rk & ArsRS()
    k = ArsRS() & f & ArsFS()
    a = InStr(s, k)
    If a = 0 Then Exit Function
    a = a + Len(k)
    b = InStr(a, s, ArsRS())
    ArsKeyVal = Mid$(s, a, b - a)
End Function


Private Function ArsNumLike(ByVal s As String) As Boolean
    Dim i As Long, n As Long, c As String, dig As Long, st As Long
    n = Len(s)
    i = 1
    If i <= n Then
        c = Mid$(s, i, 1)
        If c = "+" Or c = "-" Then i = i + 1
    End If
    Do While i <= n
        c = Mid$(s, i, 1)
        If c >= "0" And c <= "9" Then
            dig = dig + 1
        ElseIf c = "." And st = 0 Then
            st = 1
        Else
            Exit Do
        End If
        i = i + 1
    Loop
    If dig = 0 Then Exit Function
    If i <= n Then
        c = Mid$(s, i, 1)
        If c <> "e" And c <> "E" Then Exit Function
        i = i + 1
        If i <= n Then
            c = Mid$(s, i, 1)
            If c = "+" Or c = "-" Then i = i + 1
        End If
        If i > n Then Exit Function
        Do While i <= n
            c = Mid$(s, i, 1)
            If c < "0" Or c > "9" Then Exit Function
            i = i + 1
        Loop
    End If
    ArsNumLike = True
End Function


Private Function ArsNum(ByVal v As Variant, ByRef x As Double) As Boolean
    Dim s As String
    Select Case VarType(v)
        Case vbEmpty, vbNull, vbError, vbBoolean, vbObject
            Exit Function
        Case vbString
            s = Trim$(CStr(v))
            If Len(s) = 0 Then Exit Function
            s = Replace(s, ",", ".", 1, 1)
            If Not ArsNumLike(s) Then Exit Function
            x = Val(s)
            ArsNum = True
        Case Else
            x = CDbl(v)
            ArsNum = True
    End Select
End Function


Private Function ArsSame(ByVal a As Double, ByVal b As Double) As Boolean
    Dim m As Double
    m = 1
    If Abs(a) > m Then m = Abs(a)
    If Abs(b) > m Then m = Abs(b)
    ArsSame = (Abs(a - b) <= 0.000000001 * m)
End Function


Private Function ArsNumTxt(ByVal v As Variant) As String
    Dim x As Double
    If IsNull(v) Or IsEmpty(v) Then
        ArsNumTxt = "null"
        Exit Function
    End If
    x = CDbl(v)
    If x = Int(x) And Abs(x) < 1E+15 Then
        ArsNumTxt = Format$(x, "0")
    Else
        ArsNumTxt = Replace(CStr(x), ",", ".")
    End If
End Function


' ---------- Cekim kurma ----------
Private Sub ArsPullBegin(ByVal kup As String)
    arKup = kup
    arNF = 0
    arNR = 0
    arNV = 0
    arLay = ""
    arFtext = ""
    ReDim arFlN(1 To 8)
    ReDim arFlV(1 To 8)
    ReDim arRK(1 To 64)
    ReDim arVR(1 To 128)
    ReDim arVM(1 To 128)
    ReDim arVV(1 To 128)
End Sub


Private Sub ArsPullFilter(ByVal f As String, ByVal v As String)
    arNF = arNF + 1
    If arNF > UBound(arFlN) Then
        ReDim Preserve arFlN(1 To arNF * 2)
        ReDim Preserve arFlV(1 To arNF * 2)
    End If
    arFlN(arNF) = f
    arFlV(arNF) = v
End Sub


Private Sub ArsRowBegin()
    arRwND = 0
    arRwNV = 0
    ReDim arRwN(1 To 8)
    ReDim arRwV(1 To 8)
    ReDim arRwM(1 To 4)
    ReDim arRwX(1 To 4)
End Sub


Private Sub ArsRowDim(ByVal f As String, ByVal v As String)
    arRwND = arRwND + 1
    If arRwND > UBound(arRwN) Then
        ReDim Preserve arRwN(1 To arRwND * 2)
        ReDim Preserve arRwV(1 To arRwND * 2)
    End If
    arRwN(arRwND) = f
    arRwV(arRwND) = v
End Sub


Private Sub ArsRowVal(ByVal m As String, ByVal v As Variant)
    arRwNV = arRwNV + 1
    If arRwNV > UBound(arRwM) Then
        ReDim Preserve arRwM(1 To arRwNV * 2)
        ReDim Preserve arRwX(1 To arRwNV * 2)
    End If
    arRwM(arRwNV) = m
    arRwX(arRwNV) = v
End Sub


' Alan adina gore kararli siralama (az sayida alan)
Private Sub ArsSortPairs(ByRef n() As String, ByRef v() As String, ByVal cnt As Long)
    Dim i As Long, j As Long, tn As String, tv As String
    For i = 2 To cnt
        tn = n(i)
        tv = v(i)
        j = i - 1
        Do While j >= 1
            If Not (tn < n(j)) Then Exit Do
            n(j + 1) = n(j)
            v(j + 1) = v(j)
            j = j - 1
        Loop
        n(j + 1) = tn
        v(j + 1) = tv
    Next i
End Sub


Private Sub ArsRowEnd()
    Dim i As Long, j As Long, has As Boolean, x As Double, nv As Long, k As String, lay As String
    Dim vm() As String, vx() As Double
    ' Filtre alanlari satirin alanlarina eklenir
    For j = 1 To arNF
        has = False
        For i = 1 To arRwND
            If arRwN(i) = arFlN(j) Then
                has = True
                Exit For
            End If
        Next i
        If Not has Then ArsRowDim arFlN(j), arFlV(j)
    Next j
    ReDim vm(1 To arRwNV + 1)
    ReDim vx(1 To arRwNV + 1)
    For i = 1 To arRwNV
        If ArsNum(arRwX(i), x) Then
            nv = nv + 1
            vm(nv) = arRwM(i)
            vx(nv) = x
        End If
    Next i
    If nv = 0 Then Exit Sub
    ArsSortPairs arRwN, arRwV, arRwND
    For i = 1 To arRwND
        k = k & IIf(i > 1, ArsRS(), "") & arRwN(i) & ArsFS() & arRwV(i)
        lay = lay & IIf(i > 1, ArsFS(), "") & arRwN(i)
    Next i
    arNR = arNR + 1
    If arNR > UBound(arRK) Then
        ReDim Preserve arRK(1 To arNR * 2)
    End If
    arRK(arNR) = k
    If arNR = 1 Then arLay = lay
    For i = 1 To nv
        arNV = arNV + 1
        If arNV > UBound(arVR) Then
            ReDim Preserve arVR(1 To arNV * 2)
            ReDim Preserve arVM(1 To arNV * 2)
            ReDim Preserve arVV(1 To arNV * 2)
        End If
        arVR(arNV) = arNR
        arVM(arNV) = vm(i)
        arVV(arNV) = vx(i)
    Next i
End Sub


Private Sub ArsPullEnd()
    Dim i As Long
    ArsSortPairs arFlN, arFlV, arNF
    arFtext = ""
    For i = 1 To arNF
        arFtext = arFtext & IIf(i > 1, "; ", "") & arFlN(i) & "=" & arFlV(i)
    Next i
    If arNR = 0 Then
        arLay = ""
        For i = 1 To arNF
            arLay = arLay & IIf(i > 1, ArsFS(), "") & arFlN(i)
        Next i
    End If
End Sub


' ---------- Depo ----------
Private Function ArsSqlSchema() As Variant
    ArsSqlSchema = Array( _
        "CREATE TABLE IF NOT EXISTS arsiv_bilgi(anahtar TEXT PRIMARY KEY, deger TEXT)", _
        "CREATE TABLE IF NOT EXISTS arsiv_calisma(run_id INTEGER PRIMARY KEY, zaman TEXT, kup TEXT, filtreler TEXT, duzen TEXT, satir INTEGER, yeni INTEGER, degisen INTEGER, kalkan INTEGER, geri INTEGER, tur TEXT)", _
        "CREATE TABLE IF NOT EXISTS arsiv_anahtar(sid INTEGER PRIMARY KEY, kup TEXT, duzen TEXT, rkey TEXT, yil INTEGER)", _
        "CREATE TABLE IF NOT EXISTS arsiv_boyut(sid INTEGER, alan TEXT, deger TEXT, PRIMARY KEY(sid, alan))", _
        "CREATE TABLE IF NOT EXISTS arsiv_satir(sid INTEGER, olcu TEXT, deger REAL, durum TEXT, ilk_run INTEGER, son_run INTEGER, kalkis_run INTEGER, PRIMARY KEY(sid, olcu))", _
        "CREATE TABLE IF NOT EXISTS arsiv_gunluk(run_id INTEGER, sid INTEGER, olcu TEXT, eski REAL, yeni REAL, zaman TEXT, tur TEXT)", _
        "CREATE INDEX IF NOT EXISTS ix_anahtar ON arsiv_anahtar(kup, duzen, rkey)", _
        "INSERT OR IGNORE INTO arsiv_bilgi VALUES('surum','1')")
End Function


' Access: ayni tablolar; uzun metinler MEMO, karsilastirilan kup ve duzen TEXT(255)
Private Function ArsAccSchema() As Variant
    ArsAccSchema = Array( _
        "CREATE TABLE arsiv_bilgi(anahtar TEXT(255) PRIMARY KEY, deger TEXT(255))", _
        "CREATE TABLE arsiv_calisma(run_id LONG PRIMARY KEY, zaman TEXT(19), kup TEXT(255), filtreler MEMO, duzen TEXT(255), satir LONG, yeni LONG, degisen LONG, kalkan LONG, geri LONG, tur TEXT(20))", _
        "CREATE TABLE arsiv_anahtar(sid LONG PRIMARY KEY, kup TEXT(255), duzen TEXT(255), rkey MEMO, yil LONG)", _
        "CREATE TABLE arsiv_boyut(sid LONG, alan TEXT(255), deger MEMO, CONSTRAINT pk_boyut PRIMARY KEY(sid, alan))", _
        "CREATE TABLE arsiv_satir(sid LONG, olcu TEXT(255), deger DOUBLE, durum TEXT(20), ilk_run LONG, son_run LONG, kalkis_run LONG, CONSTRAINT pk_satir PRIMARY KEY(sid, olcu))", _
        "CREATE TABLE arsiv_gunluk(run_id LONG, sid LONG, olcu TEXT(255), eski DOUBLE, yeni DOUBLE, zaman TEXT(19), tur TEXT(20))", _
        "CREATE INDEX ix_anahtar ON arsiv_anahtar(kup, duzen)", _
        "INSERT INTO arsiv_bilgi VALUES('surum','1')")
End Function


Private Function ArsCmd(ByVal sql As String, ByVal prm As Variant) As Object
    Dim c As Object, i As Long, v As Variant, s As String
    Set c = CreateObject("ADODB.Command")
    Set c.ActiveConnection = arCn
    c.CommandText = sql
    c.CommandType = 1
    If IsArray(prm) Then
        For i = LBound(prm) To UBound(prm)
            v = prm(i)
            Select Case VarType(v)
                Case vbString
                    s = CStr(v)
                    If Len(s) > 250 Then
                        c.Parameters.Append c.CreateParameter("p" & i, 203, 1, Len(s) + 1, s)
                    Else
                        c.Parameters.Append c.CreateParameter("p" & i, 202, 1, 255, s)
                    End If
                Case vbNull, vbEmpty
                    c.Parameters.Append c.CreateParameter("p" & i, 5, 1, , Null)
                Case vbLong, vbInteger, vbByte
                    c.Parameters.Append c.CreateParameter("p" & i, 3, 1, , CLng(v))
                Case Else
                    c.Parameters.Append c.CreateParameter("p" & i, 5, 1, , CDbl(v))
            End Select
        Next i
    End If
    Set ArsCmd = c
End Function


Private Sub ArsExec(ByVal sql As String, ByVal prm As Variant)
    ArsCmd(sql, prm).Execute , , 128
End Sub


' Sonuc: GetRows dizisi (alan, satir) ya da Empty
Private Function ArsRows(ByVal sql As String, ByVal prm As Variant) As Variant
    Dim rs As Object
    Set rs = ArsCmd(sql, prm).Execute
    If rs.EOF Then
        ArsRows = Empty
    Else
        ArsRows = rs.GetRows
    End If
    rs.Close
End Function


Private Function ArsScalar(ByVal sql As String) As Double
    Dim r As Variant
    r = ArsRows(sql, Empty)
    If IsArray(r) Then
        If Not IsNull(r(0, 0)) Then ArsScalar = CDbl(r(0, 0))
    End If
End Function


Private Function ArsDocs() As String
    Dim s As String
    On Error Resume Next
    s = CreateObject("WScript.Shell").SpecialFolders("MyDocuments")
    Err.Clear
    On Error GoTo 0
    If Len(s) = 0 Then s = Environ$("USERPROFILE") & "\Documents"
    ArsDocs = s
End Function


Private Function ArsFolder() As String
    Dim f As String
    f = OzRegGet("ArsivKlasor")
    If Len(f) = 0 Then f = ArsDocs() & TX("\Otopano Ar\u015Fiv")
    ArsFolder = f
End Function


Private Function ArsExists(ByVal p As String) As Boolean
    On Error Resume Next
    ArsExists = (Len(Dir$(p)) > 0)
    Err.Clear
    On Error GoTo 0
End Function


Private Sub ArsMkDir(ByVal p As String)
    Dim parts As Variant, i As Long, cur As String
    On Error Resume Next
    parts = Split(p, "\")
    For i = 0 To UBound(parts)
        cur = cur & IIf(i > 0, "\", "") & parts(i)
        If i > 0 And Len(Dir$(cur, vbDirectory)) = 0 Then MkDir cur
    Next i
    Err.Clear
    On Error GoTo 0
End Sub


Private Function ArsHasAdo() As Boolean
    Dim o As Object
    On Error Resume Next
    Set o = CreateObject("ADODB.Connection")
    ArsHasAdo = (Err.Number = 0 And Not o Is Nothing)
    Err.Clear
    On Error GoTo 0
End Function


' Yedek: dosyanin o anki hli Yedek\ altina; en yeni 20 yedek kalir
Private Function ArsDoBackup(ByVal pth As String) As String
    Dim dirp As String, bnm As String, ext As String, nm As String, k As Long, f As String, lst() As String, n As Long, i As Long, ix() As Long
    k = InStrRev(pth, "\")
    dirp = Left$(pth, k) & "Yedek"
    ArsMkDir dirp
    bnm = Mid$(pth, k + 1)
    ext = Mid$(bnm, InStrRev(bnm, "."))
    bnm = Left$(bnm, InStrRev(bnm, ".") - 1)
    nm = bnm & "_" & Format$(Now, "yyyymmdd_hhnnss") & ext
    k = 1
    Do While ArsExists(dirp & "\" & nm)
        k = k + 1
        nm = bnm & "_" & Format$(Now, "yyyymmdd_hhnnss") & "_" & k & ext
    Loop
    FileCopy pth, dirp & "\" & nm
    ' Eski yedekler
    ReDim lst(1 To 64)
    f = Dir$(dirp & "\" & bnm & "_*" & ext)
    Do While Len(f) > 0
        n = n + 1
        If n > UBound(lst) Then
            ReDim Preserve lst(1 To n * 2)
        End If
        lst(n) = f
        f = Dir$()
    Loop
    If n > 20 Then
        ArsIdxFill ix, n
        ArsSortIdx lst, ix, n
        For i = 1 To n - 20
            On Error Resume Next
            Kill dirp & "\" & lst(ix(i))
            Err.Clear
            On Error GoTo 0
        Next i
    End If
    ArsDoBackup = nm
End Function


' Arsivi acar: once yedek, sonra baglanti. Dosya yoksa SQLite denenir, olmazsa Access kurulur.
Private Function ArsOpen(ByVal folder As String, ByVal allowMem As Boolean) As Boolean
    Dim pS As String, pA As String, cat As Object, s As Variant, i As Long
    arErr = ""
    arBackup = ""
    Set arCn = Nothing
    If Not ArsHasAdo() Then
        If allowMem Or arMemOk Then
            arBk = "mem"
            arPath = ""
            ArsOpen = True
        Else
            arErr = T2(TX("Bu bilgisayarda veritaban\u0131 ba\u011Flant\u0131s\u0131 (ADO) yok."), "No database connection (ADO) on this computer.")
        End If
        Exit Function
    End If
    ArsMkDir folder
    pS = folder & "\otopano_arsiv.sqlite"
    pA = folder & "\otopano_arsiv.accdb"
    On Error GoTo Fail
    If ArsExists(pS) Then
        arPath = pS
        arBk = "sqlite"
    ElseIf ArsExists(pA) Then
        arPath = pA
        arBk = "access"
    Else
        arPath = ""
    End If
    If Len(arPath) > 0 And Not arSkipBk Then arBackup = ArsDoBackup(arPath)
    If arBk = "sqlite" And Len(arPath) > 0 Then
        Set arCn = CreateObject("ADODB.Connection")
        ArsCnOpen "DRIVER=SQLite3 ODBC Driver;Database=" & arPath & ";"
    ElseIf arBk = "access" And Len(arPath) > 0 Then
        Set arCn = CreateObject("ADODB.Connection")
        ArsCnOpen "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & arPath & ";"
    Else
        ' Yeni arsiv: SQLite surucusu varsa SQLite, yoksa Access
        On Error Resume Next
        Set arCn = CreateObject("ADODB.Connection")
        ArsCnOpen "DRIVER=SQLite3 ODBC Driver;Database=" & pS & ";"
        If Err.Number = 0 Then
            arBk = "sqlite"
            arPath = pS
        Else
            Err.Clear
            Set arCn = Nothing
            Set cat = CreateObject("ADOX.Catalog")
            cat.Create "Provider=Microsoft.ACE.OLEDB.12.0;Data Source=" & pA & ";"
            If Err.Number = 0 Then
                Set arCn = cat.ActiveConnection
                arBk = "access"
                arPath = pA
            End If
            Err.Clear
        End If
        On Error GoTo Fail
        If arCn Is Nothing Then
            If allowMem Or arMemOk Then
                arBk = "mem"
                arPath = ""
                ArsOpen = True
            Else
                arErr = T2(TX("Ar\u015Fiv i\u00E7in SQLite ODBC s\u00FCr\u00FCc\u00FCs\u00FC ya da Microsoft Access Database Engine gerekli. Kurulum: proje dok\u00FCman\u0131, K\u00FCp ar\u015Fivi b\u00F6l\u00FCm\u00FC."), "The archive needs the SQLite ODBC driver or the Microsoft Access Database Engine. See the project document, Cube archive section.")
            End If
            Exit Function
        End If
    End If
    If arBk = "sqlite" Then
        s = ArsSqlSchema()
    Else
        s = ArsAccSchema()
    End If
    For i = 0 To UBound(s)
        On Error Resume Next
        arCn.Execute CStr(s(i)), , 128
        Err.Clear
        On Error GoTo Fail
    Next i
    ArsOpen = True
    Exit Function
Fail:
    arErr = Err.Description
    Err.Clear
    On Error Resume Next
    If Not arCn Is Nothing Then CallByName arCn, "Close", 1
    Set arCn = Nothing
End Function


' LibreOffice Basic ".Open" yazimini dosya acma deyimi sanir: baglanti CallByName ile acilir
Private Sub ArsCnOpen(ByVal cs As String)
    CallByName arCn, "Open", 1, cs
End Sub


Private Sub ArsClose()
    On Error Resume Next
    If Not arCn Is Nothing Then CallByName arCn, "Close", 1
    Set arCn = Nothing
    Err.Clear
End Sub


Private Sub ArsMemReset()
    arkN = 0
    arsN = 0
    argN = 0
    arrN = 0
    ReDim arkKup(1 To 64)
    ReDim arkDuz(1 To 64)
    ReDim arkRk(1 To 64)
    ReDim arkYil(1 To 64)
    ReDim arsSid(1 To 128)
    ReDim arsOl(1 To 128)
    ReDim arsDg(1 To 128)
    ReDim arsDu(1 To 128)
    ReDim arsIlk(1 To 128)
    ReDim arsSon(1 To 128)
    ReDim arsKal(1 To 128)
    ReDim argRun(1 To 64)
    ReDim argSid(1 To 64)
    ReDim argOl(1 To 64)
    ReDim argEs(1 To 64)
    ReDim argYe(1 To 64)
    ReDim argZ(1 To 64)
    ReDim argTur(1 To 64)
    ArsRunsAlloc 16
    Set arsIdx = ArsMapNew()
End Sub


Private Sub ArsRunsAlloc(ByVal n As Long)
    ReDim Preserve arrId(1 To n)
    ReDim Preserve arrZ(1 To n)
    ReDim Preserve arrKup(1 To n)
    ReDim Preserve arrDuz(1 To n)
    ReDim Preserve arrTur(1 To n)
    ReDim Preserve arrFil(1 To n)
    ReDim Preserve arrSat(1 To n)
    ReDim Preserve arrYeni(1 To n)
    ReDim Preserve arrDeg(1 To n)
    ReDim Preserve arrKal(1 To n)
    ReDim Preserve arrGeri(1 To n)
End Sub


' Bir kup ve duzenin kayitlari
Private Sub ArsFetch(ByVal kup As String, ByVal lay As String)
    Dim r As Variant, i As Long, j As Long
    arfN = 0
    If arBk = "mem" Then
        ReDim arfSid(1 To arsN + 1)
        ReDim arfRk(1 To arsN + 1)
        ReDim arfYil(1 To arsN + 1)
        ReDim arfOl(1 To arsN + 1)
        ReDim arfDg(1 To arsN + 1)
        ReDim arfDu(1 To arsN + 1)
        ReDim arfIlk(1 To arsN + 1)
        For i = 1 To arsN
            j = arsSid(i)
            If arkKup(j) = kup And arkDuz(j) = lay Then
                arfN = arfN + 1
                arfSid(arfN) = j
                arfRk(arfN) = arkRk(j)
                arfYil(arfN) = arkYil(j)
                arfOl(arfN) = arsOl(i)
                arfDg(arfN) = arsDg(i)
                arfDu(arfN) = arsDu(i)
                arfIlk(arfN) = arsIlk(i)
            End If
        Next i
        Exit Sub
    End If
    r = ArsRows("SELECT a.sid, a.rkey, a.yil, s.olcu, s.deger, s.durum, s.ilk_run FROM arsiv_anahtar AS a INNER JOIN arsiv_satir AS s ON s.sid = a.sid WHERE a.kup = ? AND a.duzen = ?", Array(kup, lay))
    If Not IsArray(r) Then
        ReDim arfSid(1 To 1)
        Exit Sub
    End If
    arfN = UBound(r, 2) + 1
    ReDim arfSid(1 To arfN)
    ReDim arfRk(1 To arfN)
    ReDim arfYil(1 To arfN)
    ReDim arfOl(1 To arfN)
    ReDim arfDg(1 To arfN)
    ReDim arfDu(1 To arfN)
    ReDim arfIlk(1 To arfN)
    For i = 1 To arfN
        arfSid(i) = CLng(r(0, i - 1))
        arfRk(i) = CStr(r(1, i - 1))
        arfYil(i) = IIf(IsNull(r(2, i - 1)), Null, r(2, i - 1))
        If Not IsNull(arfYil(i)) Then arfYil(i) = CLng(arfYil(i))
        arfOl(i) = CStr(r(3, i - 1))
        arfDg(i) = CDbl(r(4, i - 1))
        arfDu(i) = CStr(r(5, i - 1))
        arfIlk(i) = CLng(r(6, i - 1))
    Next i
End Sub


Private Sub ArsFetchRuns()
    Dim r As Variant, i As Long
    If arBk = "mem" Then Exit Sub
    arrN = 0
    r = ArsRows("SELECT run_id, zaman, kup, duzen, tur, filtreler, satir, yeni, degisen, kalkan, geri FROM arsiv_calisma ORDER BY run_id", Empty)
    If Not IsArray(r) Then Exit Sub
    arrN = UBound(r, 2) + 1
    ArsRunsAlloc arrN
    For i = 1 To arrN
        arrId(i) = CLng(r(0, i - 1))
        arrZ(i) = CStr(r(1, i - 1))
        arrKup(i) = CStr(r(2, i - 1))
        arrDuz(i) = CStr(r(3, i - 1))
        arrTur(i) = CStr(r(4, i - 1))
        arrFil(i) = "" & r(5, i - 1)
        arrSat(i) = CLng(r(6, i - 1))
        arrYeni(i) = CLng(r(7, i - 1))
        arrDeg(i) = CLng(r(8, i - 1))
        arrKal(i) = CLng(r(9, i - 1))
        arrGeri(i) = CLng(r(10, i - 1))
    Next i
End Sub


Private Function ArsMaxRun() As Long
    Dim i As Long
    If arBk = "mem" Then
        For i = 1 To arrN
            If arrId(i) > ArsMaxRun Then ArsMaxRun = arrId(i)
        Next i
    Else
        ArsMaxRun = CLng(ArsScalar("SELECT MAX(run_id) FROM arsiv_calisma"))
    End If
End Function


Private Function ArsMaxSid() As Long
    If arBk = "mem" Then
        ArsMaxSid = arkN
    Else
        ArsMaxSid = CLng(ArsScalar("SELECT MAX(sid) FROM arsiv_anahtar"))
    End If
End Function


Private Sub ArsInsKey(ByVal sid As Long, ByVal kup As String, ByVal lay As String, ByVal rk As String, ByVal y As Variant)
    Dim p As Variant, i As Long, q As Long
    If arBk = "mem" Then
        arkN = sid
        If sid > UBound(arkKup) Then
            ReDim Preserve arkKup(1 To sid * 2)
            ReDim Preserve arkDuz(1 To sid * 2)
            ReDim Preserve arkRk(1 To sid * 2)
            ReDim Preserve arkYil(1 To sid * 2)
        End If
        arkKup(sid) = kup
        arkDuz(sid) = lay
        arkRk(sid) = rk
        arkYil(sid) = y
        Exit Sub
    End If
    ArsExec "INSERT INTO arsiv_anahtar VALUES(?,?,?,?,?)", Array(sid, kup, lay, rk, y)
    p = Split(rk, ArsRS())
    For i = 0 To UBound(p)
        q = InStr(p(i), ArsFS())
        ArsExec "INSERT INTO arsiv_boyut VALUES(?,?,?)", Array(sid, Left$(p(i), q - 1), Mid$(p(i), q + 1))
    Next i
End Sub


Private Sub ArsInsSatir(ByVal sid As Long, ByVal ol As String, ByVal v As Double, ByVal run As Long)
    If arBk = "mem" Then
        arsN = arsN + 1
        If arsN > UBound(arsSid) Then
            ReDim Preserve arsSid(1 To arsN * 2)
            ReDim Preserve arsOl(1 To arsN * 2)
            ReDim Preserve arsDg(1 To arsN * 2)
            ReDim Preserve arsDu(1 To arsN * 2)
            ReDim Preserve arsIlk(1 To arsN * 2)
            ReDim Preserve arsSon(1 To arsN * 2)
            ReDim Preserve arsKal(1 To arsN * 2)
        End If
        arsSid(arsN) = sid
        arsOl(arsN) = ol
        arsDg(arsN) = v
        arsDu(arsN) = "aktif"
        arsIlk(arsN) = run
        arsSon(arsN) = run
        arsKal(arsN) = Null
        ArsMapSet arsIdx, sid & ArsFS() & ol, arsN
        Exit Sub
    End If
    ArsExec "INSERT INTO arsiv_satir VALUES(?,?,?,?,?,?,?)", Array(sid, ol, v, "aktif", run, run, Null)
End Sub


' tur: degisti, geri_geldi, kalkti
Private Sub ArsUpdSatir(ByVal tur As String, ByVal sid As Long, ByVal ol As String, ByVal eski As Double, ByVal v As Double, ByVal run As Long, ByVal zaman As String)
    Dim i As Long, yeni As Variant
    yeni = v
    If tur = "kalkti" Then yeni = Null
    If arBk = "mem" Then
        i = ArsMapGet(arsIdx, sid & ArsFS() & ol)
        If tur = "degisti" Then
            arsDg(i) = v
            arsSon(i) = run
        ElseIf tur = "geri_geldi" Then
            arsDg(i) = v
            arsDu(i) = "aktif"
            arsSon(i) = run
            arsKal(i) = Null
        Else
            arsDu(i) = "kaynakta_yok"
            arsKal(i) = run
        End If
        argN = argN + 1
        If argN > UBound(argRun) Then
            ReDim Preserve argRun(1 To argN * 2)
            ReDim Preserve argSid(1 To argN * 2)
            ReDim Preserve argOl(1 To argN * 2)
            ReDim Preserve argEs(1 To argN * 2)
            ReDim Preserve argYe(1 To argN * 2)
            ReDim Preserve argZ(1 To argN * 2)
            ReDim Preserve argTur(1 To argN * 2)
        End If
        argRun(argN) = run
        argSid(argN) = sid
        argOl(argN) = ol
        argEs(argN) = eski
        argYe(argN) = yeni
        argZ(argN) = zaman
        argTur(argN) = tur
        Exit Sub
    End If
    If tur = "degisti" Then
        ArsExec "UPDATE arsiv_satir SET deger = ?, son_run = ? WHERE sid = ? AND olcu = ?", Array(v, run, sid, ol)
    ElseIf tur = "geri_geldi" Then
        ArsExec "UPDATE arsiv_satir SET deger = ?, durum = 'aktif', son_run = ?, kalkis_run = NULL WHERE sid = ? AND olcu = ?", Array(v, run, sid, ol)
    Else
        ArsExec "UPDATE arsiv_satir SET durum = 'kaynakta_yok', kalkis_run = ? WHERE sid = ? AND olcu = ?", Array(run, sid, ol)
    End If
    ArsExec "INSERT INTO arsiv_gunluk VALUES(?,?,?,?,?,?,?)", Array(run, sid, ol, eski, yeni, zaman, tur)
End Sub


Private Sub ArsInsRun(ByVal run As Long, ByVal zaman As String, ByVal tur As String)
    If arBk = "mem" Then
        arrN = arrN + 1
        If arrN > UBound(arrId) Then ArsRunsAlloc arrN * 2
        arrId(arrN) = run
        arrZ(arrN) = zaman
        arrKup(arrN) = arKup
        arrDuz(arrN) = arLay
        arrTur(arrN) = tur
        arrFil(arrN) = arFtext
        arrSat(arrN) = arResSatir
        arrYeni(arrN) = arResYeni
        arrDeg(arrN) = arResDeg
        arrKal(arrN) = arResKal
        arrGeri(arrN) = arResGeri
        Exit Sub
    End If
    ArsExec "INSERT INTO arsiv_calisma VALUES(?,?,?,?,?,?,?,?,?,?,?)", Array(run, zaman, arKup, arFtext, arLay, arResSatir, arResYeni, arResDeg, arResKal, arResGeri, tur)
End Sub


' ---------- Fark ve yazim (JS: arsDiff + ArsStore.apply) ----------
Private Sub ArsApply(ByVal zaman As String, ByVal tur As String)
    Dim ex As Object, seen As Object, sidOf As Object, i As Long, k As String, e As Long, rk As String
    Dim opT() As String, opKey() As String, opE() As Long, opV() As Long, opN As Long, ix() As Long, srt() As String
    Dim run As Long, nextSid As Long, sid As Long, inScope As Boolean, j As Long, inTx As Boolean, en As Long, ed As String
    ArsFetch arKup, arLay
    Set ex = ArsMapNew()
    Set sidOf = ArsMapNew()
    For i = 1 To arfN
        ArsMapSet ex, arfRk(i) & ArsRS() & ArsRS() & arfOl(i), i
        If Not ArsMapHas(sidOf, arfRk(i)) Then ArsMapSet sidOf, arfRk(i), arfSid(i)
    Next i
    Set seen = ArsMapNew()
    ReDim opT(1 To arNV + arfN + 1)
    ReDim opKey(1 To arNV + arfN + 1)
    ReDim opE(1 To arNV + arfN + 1)
    ReDim opV(1 To arNV + arfN + 1)
    For i = 1 To arNV
        rk = arRK(arVR(i))
        k = rk & ArsRS() & ArsRS() & arVM(i)
        If Not ArsMapHas(seen, k) Then
            ArsMapSet seen, k, 1
            e = 0
            If ArsMapHas(ex, k) Then e = ArsMapGet(ex, k)
            If e = 0 Then
                opN = opN + 1
                opT(opN) = "yeni"
                opKey(opN) = rk & ArsRS() & arVM(i)
                opE(opN) = 0
                opV(opN) = i
            ElseIf arfDu(e) <> "aktif" Then
                opN = opN + 1
                opT(opN) = "geri"
                opKey(opN) = arfRk(e) & ArsRS() & arfOl(e)
                opE(opN) = e
                opV(opN) = i
            ElseIf Not ArsSame(arfDg(e), arVV(i)) Then
                opN = opN + 1
                opT(opN) = "degisti"
                opKey(opN) = arfRk(e) & ArsRS() & arfOl(e)
                opE(opN) = e
                opV(opN) = i
            End If
        End If
    Next i
    For e = 1 To arfN
        If arfDu(e) = "aktif" Then
            If Not ArsMapHas(seen, arfRk(e) & ArsRS() & ArsRS() & arfOl(e)) Then
                inScope = True
                For j = 1 To arNF
                    If InStr(ArsRS() & arfRk(e) & ArsRS(), ArsRS() & arFlN(j) & ArsFS() & arFlV(j) & ArsRS()) = 0 Then
                        inScope = False
                        Exit For
                    End If
                Next j
                If inScope Then
                    opN = opN + 1
                    opT(opN) = "kalkti"
                    opKey(opN) = arfRk(e) & ArsRS() & arfOl(e)
                    opE(opN) = e
                    opV(opN) = 0
                End If
            End If
        End If
    Next e
    ' Tur, sonra anahtar sirasi
    ReDim srt(1 To opN + 1)
    For i = 1 To opN
        srt(i) = opT(i) & ChrW(1) & opKey(i)
    Next i
    ArsIdxFill ix, opN
    ArsSortIdx srt, ix, opN
    ArsFetchRuns
    run = ArsMaxRun() + 1
    nextSid = ArsMaxSid()
    arResRun = run
    arResSatir = arNV
    arResYeni = 0
    arResDeg = 0
    arResKal = 0
    arResGeri = 0
    On Error GoTo Fail
    If arBk <> "mem" Then
        arCn.BeginTrans
        inTx = True
    End If
    For j = 1 To opN
        i = ix(j)
        e = opE(i)
        Select Case opT(i)
            Case "yeni"
                arResYeni = arResYeni + 1
                rk = arRK(arVR(opV(i)))
                If ArsMapHas(sidOf, rk) Then
                    sid = ArsMapGet(sidOf, rk)
                Else
                    nextSid = nextSid + 1
                    sid = nextSid
                    ArsInsKey sid, arKup, arLay, rk, ArsKeyYear(rk)
                    ArsMapSet sidOf, rk, sid
                End If
                ArsInsSatir sid, arVM(opV(i)), arVV(opV(i)), run
            Case "degisti"
                arResDeg = arResDeg + 1
                ArsUpdSatir "degisti", arfSid(e), arfOl(e), arfDg(e), arVV(opV(i)), run, zaman
            Case "geri"
                arResGeri = arResGeri + 1
                ArsUpdSatir "geri_geldi", arfSid(e), arfOl(e), arfDg(e), arVV(opV(i)), run, zaman
            Case Else
                arResKal = arResKal + 1
                ArsUpdSatir "kalkti", arfSid(e), arfOl(e), arfDg(e), 0, run, zaman
        End Select
    Next j
    ArsInsRun run, zaman, tur
    If inTx Then arCn.CommitTrans
    Exit Sub
Fail:
    en = Err.Number
    ed = Err.Description
    If inTx Then
        On Error Resume Next
        arCn.RollbackTrans
    End If
    On Error GoTo 0
    Err.Raise en, , ed
End Sub


' ---------- Rapor (JS: arsReport) ----------
Private Function ArsMainLayout(ByVal kup As String) As String
    Dim i As Long, best As Long, bestG As Long
    ArsFetchRuns
    For i = 1 To arrN
        If arrKup(i) = kup Then
            If arrTur(i) = "guncelle" Then
                If bestG = 0 Then
                    bestG = i
                ElseIf arrId(i) > arrId(bestG) Then
                    bestG = i
                End If
            End If
            If best = 0 Then
                best = i
            ElseIf arrId(i) > arrId(best) Then
                best = i
            End If
        End If
    Next i
    If bestG > 0 Then
        ArsMainLayout = arrDuz(bestG)
    ElseIf best > 0 Then
        ArsMainLayout = arrDuz(best)
    End If
End Function


Private Function ArsLastCube() As String
    Dim i As Long, best As Long
    ArsFetchRuns
    For i = 1 To arrN
        If best = 0 Then
            best = i
        ElseIf arrId(i) > arrId(best) Then
            best = i
        End If
    Next i
    If best > 0 Then ArsLastCube = arrKup(best)
End Function


Private Function ArsYearsTxt(ByVal m As Object, ByRef keys() As String, ByVal n As Long) As String
    Dim ix() As Long, i As Long
    ArsIdxFill ix, n
    ArsSortIdx keys, ix, n
    For i = 1 To n
        ArsYearsTxt = ArsYearsTxt & IIf(i > 1, ",", "") & keys(ix(i))
    Next i
End Function


Private Function ArsReport(ByVal kup As String) As Boolean
    Dim lay As String, i As Long, j As Long, g As Long, live As Object, liveK() As String, nLive As Long, mm As Object, mK() As String, ix() As Long
    Dim grp As Object, fromArc As Boolean, gRk() As String, gYil() As Variant, gKay() As String, gIlk() As Long, gV() As Variant, nG As Long, runT As Object
    Dim yk As String, ym As Object, ysrt() As String, yArcM As Object, yArcK() As String, nArc As Long, mi As Long
    arpN = 0
    aryyN = 0
    arpNM = 0
    lay = ArsMainLayout(kup)
    If Len(lay) = 0 Then Exit Function
    arpF = Split(lay, ArsFS())
    arpNF = UBound(arpF) + 1
    ArsFetch kup, lay
    Set runT = ArsMapNew()
    For i = 1 To arrN
        ArsMapSet runT, CStr(arrId(i)), arrZ(i)
    Next i
    Set live = ArsMapNew()
    ReDim liveK(1 To arfN + 1)
    Set mm = ArsMapNew()
    ReDim mK(1 To arfN + 1)
    For i = 1 To arfN
        If arfDu(i) = "aktif" And Not IsNull(arfYil(i)) Then
            If Not ArsMapHas(live, CStr(arfYil(i))) Then
                ArsMapSet live, CStr(arfYil(i)), 1
                nLive = nLive + 1
                liveK(nLive) = CStr(arfYil(i))
            End If
        End If
        If Not ArsMapHas(mm, arfOl(i)) Then
            arpNM = arpNM + 1
            ArsMapSet mm, arfOl(i), 0
            mK(arpNM) = arfOl(i)
        End If
    Next i
    ArsIdxFill ix, arpNM
    ArsSortIdx mK, ix, arpNM
    ReDim arpM(1 To arpNM + 1)
    For i = 1 To arpNM
        arpM(i) = mK(ix(i))
        ArsMapSet mm, arpM(i), i
    Next i
    Set grp = ArsMapNew()
    ReDim gRk(1 To arfN + 1)
    ReDim gYil(1 To arfN + 1)
    ReDim gKay(1 To arfN + 1)
    ReDim gIlk(1 To arfN + 1)
    ReDim gV(1 To arfN + 1, 1 To arpNM + 1)
    For i = 1 To arfN
        fromArc = (arfDu(i) <> "aktif")
        If fromArc And Not IsNull(arfYil(i)) Then
            If ArsMapHas(live, CStr(arfYil(i))) Then GoTo NextRow
        End If
        If ArsMapHas(grp, arfRk(i)) Then
            g = ArsMapGet(grp, arfRk(i))
        Else
            nG = nG + 1
            g = nG
            ArsMapSet grp, arfRk(i), g
            gRk(g) = arfRk(i)
            gYil(g) = arfYil(i)
            gKay(g) = IIf(fromArc, TX("Ar\u015Fiv"), TX("K\u00FCp"))
            gIlk(g) = arfIlk(i)
            For j = 1 To arpNM
                gV(g, j) = Null
            Next j
        End If
        mi = ArsMapGet(mm, arfOl(i))
        gV(g, mi) = arfDg(i)
        If arfIlk(i) < gIlk(g) Then gIlk(g) = arfIlk(i)
NextRow:
    Next i
    ArsIdxFill ix, nG
    ArsSortIdx gRk, ix, nG
    arpN = nG
    ReDim arpRk(1 To nG + 1)
    ReDim arpV(1 To nG + 1, 1 To arpNF + arpNM + 1)
    ReDim arpKay(1 To nG + 1)
    ReDim arpYil(1 To nG + 1)
    ReDim arpGir(1 To nG + 1)
    Set ym = ArsMapNew()
    ReDim aryyYil(1 To nG + 1)
    ReDim aryyKay(1 To nG + 1)
    ReDim aryySat(1 To nG + 1)
    ReDim aryyTop(1 To nG + 1, 1 To arpNM + 1)
    ReDim ysrt(1 To nG + 1)
    Set yArcM = ArsMapNew()
    ReDim yArcK(1 To nG + 1)
    For i = 1 To nG
        g = ix(i)
        arpRk(i) = gRk(g)
        For j = 1 To arpNF
            arpV(i, j) = ArsKeyVal(gRk(g), arpF(j - 1))
        Next j
        For j = 1 To arpNM
            arpV(i, arpNF + j) = gV(g, j)
        Next j
        arpKay(i) = gKay(g)
        arpYil(i) = gYil(g)
        arpGir(i) = ""
        If ArsMapHas(runT, CStr(gIlk(g))) Then arpGir(i) = ArsMapGet(runT, CStr(gIlk(g)))
        yk = IIf(IsNull(gYil(g)), "?", CStr(gYil(g))) & vbTab & gKay(g)
        If ArsMapHas(ym, yk) Then
            j = ArsMapGet(ym, yk)
        Else
            aryyN = aryyN + 1
            j = aryyN
            ArsMapSet ym, yk, j
            aryyYil(j) = gYil(g)
            aryyKay(j) = gKay(g)
            ysrt(j) = Format$(IIf(IsNull(gYil(g)), 0, gYil(g)), "0000000000") & ChrW(1) & gKay(g)
        End If
        aryySat(j) = aryySat(j) + 1
        For mi = 1 To arpNM
            If Not IsNull(gV(g, mi)) Then aryyTop(j, mi) = aryyTop(j, mi) + gV(g, mi)
        Next mi
        If gKay(g) = TX("Ar\u015Fiv") Then
            If Not ArsMapHas(yArcM, IIf(IsNull(gYil(g)), "null", CStr(gYil(g)))) Then
                ArsMapSet yArcM, IIf(IsNull(gYil(g)), "null", CStr(gYil(g))), 1
                nArc = nArc + 1
                yArcK(nArc) = IIf(IsNull(gYil(g)), "null", CStr(gYil(g)))
            End If
        End If
    Next i
    ' Yil tablosu: yil, sonra kaynak
    ArsSortYears ysrt
    arpLive = ArsYearsTxt(live, liveK, nLive)
    arpArc = ArsYearsTxt(yArcM, yArcK, nArc)
    ArsReport = True
End Function


Private Sub ArsSortYears(ByRef ysrt() As String)
    Dim ix() As Long, i As Long, j As Long, y() As Variant, k() As String, s() As Long, t() As Double
    If aryyN < 2 Then Exit Sub
    ArsIdxFill ix, aryyN
    ArsSortIdx ysrt, ix, aryyN
    ReDim y(1 To aryyN)
    ReDim k(1 To aryyN)
    ReDim s(1 To aryyN)
    ReDim t(1 To aryyN, 1 To arpNM + 1)
    For i = 1 To aryyN
        y(i) = aryyYil(ix(i))
        k(i) = aryyKay(ix(i))
        s(i) = aryySat(ix(i))
        For j = 1 To arpNM
            t(i, j) = aryyTop(ix(i), j)
        Next j
    Next i
    For i = 1 To aryyN
        aryyYil(i) = y(i)
        aryyKay(i) = k(i)
        aryySat(i) = s(i)
        For j = 1 To arpNM
            aryyTop(i, j) = t(i, j)
        Next j
    Next i
End Sub


' ---------- Kaynaklar: demo kup ve gercek PivotTable ----------
Private Function ArsPM(ByVal s As Double) As Double
    Dim x As Double, q As Double
    x = s * 16807#
    q = Int(x / 2147483647#)
    x = x - q * 2147483647#
    If x < 0 Then x = x + 2147483647#
    If x >= 2147483647# Then x = x - 2147483647#
    ArsPM = x
End Function


Private Function ArsDMod(ByVal x As Double, ByVal m As Double) As Double
    ArsDMod = x - Int(x / m) * m
End Function


Private Function ArsDemoRegions() As Variant
    ArsDemoRegions = Array("Akdeniz", "Ege", TX("\u0130\u00E7 Anadolu"), "Marmara")
End Function


Private Function ArsDemoGroups() As Variant
    ArsDemoGroups = Array(TX("Ayd\u0131nlatma"), "Mobilya", "Tekstil")
End Function


Private Sub ArsDemoCell(ByVal y As Long, ByVal m As Long, ByVal ri As Long, ByVal gi As Long, ByRef adet As Double, ByRef ciro As Double)
    Dim s As Double, price As Variant
    price = Array(400, 1500, 250)
    s = ((CDbl(y) * 13 + m) * 7 + ri) * 5 + gi + 1
    s = ArsPM(ArsPM(s))
    adet = 20 + ArsDMod(s, 81)
    If ardVer >= 2 And y = 2026 And m = 11 And ri = 1 Then adet = adet + 5
    If ardVer >= 2 And y = 2025 And m = 6 And ri = 0 Then adet = adet - 3
    ciro = adet * price(gi) + ArsDMod(s, 997)
End Sub


Private Function ArsDemoMonths() As String
    Dim y As Long, m As Long, last As Long, s As String
    For y = ardFrom To ardTo
        last = 12
        If y = ardTo Then last = ardLast
        For m = 1 To last
            s = s & IIf(Len(s) > 0, ";", "") & y & "-" & Format$(m, "00")
        Next m
    Next y
    ArsDemoMonths = s
End Function


Private Sub ArsDemoInit()
    ardFrom = 2024
    ardTo = 2026
    ardLast = 12
    ardVer = 1
    ardLay = "ana"
    ardPageG = TX("(T\u00FCm\u00FC)")
    ardPageAy = TX("(T\u00FCm\u00FC)")
End Sub


Private Sub ArsDemoPull()
    Dim gSel As Variant, gIdx() As Long, nG As Long, months As Variant, i As Long, ri As Long, gi As Long, y As Long, m As Long
    Dim a As Double, c As Double, x As Double, z As Double, agg As Object, kk() As String, ka() As Double, kc() As Double, nk As Long, k As String, reg As Variant, p As Variant, grp As Variant
    gSel = Split(ardPageG, ";")
    grp = ArsDemoGroups()
    If gSel(0) = TX("(T\u00FCm\u00FC)") Then
        nG = 3
        ReDim gIdx(1 To 3)
        For i = 1 To 3
            gIdx(i) = i - 1
        Next i
    Else
        nG = UBound(gSel) + 1
        ReDim gIdx(1 To nG)
        For i = 1 To nG
            For gi = 0 To 2
                If grp(gi) = gSel(i - 1) Then gIdx(i) = gi
            Next gi
        Next i
    End If
    If ardLay = "ana" Then months = Split(ArsDemoMonths(), ";") Else months = Split(ardPageAy, ";")
    ArsPullBegin TX("Sat\u0131\u015F k\u00FCp\u00FC (demo)")
    ArsPullFilter TX("\u00DCr\u00FCn grubu"), ardPageG
    If ardLay <> "ana" Then ArsPullFilter "Ay", ardPageAy
    reg = ArsDemoRegions()
    Set agg = ArsMapNew()
    ReDim kk(1 To (UBound(months) + 1) * 4 + 1)
    ReDim ka(1 To (UBound(months) + 1) * 4 + 1)
    ReDim kc(1 To (UBound(months) + 1) * 4 + 1)
    For i = 0 To UBound(months)
        y = CLng(Left$(months(i), 4))
        m = CLng(Mid$(months(i), 6, 2))
        For ri = 0 To 3
            a = 0
            c = 0
            For gi = 1 To nG
                ArsDemoCell y, m, ri, gIdx(gi), x, z
                a = a + x
                c = c + z
            Next gi
            If ardLay = "ana" Then k = y & vbTab & months(i) & vbTab & reg(ri) Else k = reg(ri)
            If ArsMapHas(agg, k) Then
                gi = ArsMapGet(agg, k)
            Else
                nk = nk + 1
                gi = nk
                ArsMapSet agg, k, gi
                kk(gi) = k
            End If
            ka(gi) = ka(gi) + a
            kc(gi) = kc(gi) + c
        Next ri
    Next i
    For i = 1 To nk
        p = Split(kk(i), vbTab)
        ArsRowBegin
        If ardLay = "ana" Then
            ArsRowDim TX("Y\u0131l"), CStr(p(0))
            ArsRowDim "Ay", CStr(p(1))
            ArsRowDim TX("B\u00F6lge"), CStr(p(2))
        Else
            ArsRowDim TX("B\u00F6lge"), CStr(p(0))
        End If
        ArsRowVal "Adet", ka(i)
        ArsRowVal "Ciro", kc(i)
        ArsRowEnd
    Next i
    ArsPullEnd
End Sub


' Rapor filtresinin secili degeri: baslik (caption) olarak; yoksa teknik ad
Private Function ArsPageText(ByVal cf As Object) As String
    Dim pf As Object, a As Variant, i As Long, s As String, u As String, cp As String
    On Error Resume Next
    Set pf = cf.PivotFields(1)
    If pf.EnableMultiplePageItems Then
        a = pf.VisibleItemsList
        If IsArray(a) Then
            For i = LBound(a) To UBound(a)
                u = CStr(a(i))
                cp = ""
                cp = pf.PivotItems(u).Caption
                If Len(cp) = 0 Then cp = u
                s = s & IIf(Len(s) > 0, ";", "") & cp
            Next i
        End If
    Else
        u = pf.CurrentPageName
        cp = ""
        cp = pf.PivotItems(u).Caption
        If Len(cp) = 0 Then cp = u
        s = cp
    End If
    Err.Clear
    On Error GoTo 0
    If Len(s) = 0 Or InStr(1, s, "[All]", vbTextCompare) > 0 Or KupIsAll(s) Or LCase$(s) = "all" Then s = TX("(T\u00FCm\u00FC)")
    ArsPageText = s
End Function


' Gercek kup: deger hucreleri tek tek okunur (alt toplam ve genel toplam alinmaz)
Private Sub ArsPullPivot(ByVal pt As Object)
    Dim cf As Object, c As Object, pc As Object, it As Object, typ As Long, n As Long, tot As Long
    ArsPullBegin KupConn(pt)
    For Each cf In pt.CubeFields
        If cf.CubeFieldType = 1 Then
            If cf.Orientation = 3 Then ArsPullFilter cf.Caption, ArsPageText(cf)
        End If
    Next cf
    tot = pt.DataBodyRange.Cells.Count
    For Each c In pt.DataBodyRange.Cells
        n = n + 1
        If n Mod 500 = 0 Then
            Application.StatusBar = T2(TX("Ar\u015Fiv: "), "Archive: ") & n & " / " & tot
        End If
        Set pc = Nothing
        typ = -1
        On Error Resume Next
        Set pc = c.PivotCell
        typ = pc.PivotCellType
        Err.Clear
        On Error GoTo 0
        If typ = 0 Then
            ArsRowBegin
            For Each it In pc.RowItems
                If it.Parent.Orientation <> 4 Then ArsRowDim it.Parent.Caption, it.Caption
            Next it
            For Each it In pc.ColumnItems
                If it.Parent.Orientation <> 4 Then ArsRowDim it.Parent.Caption, it.Caption
            Next it
            ArsRowVal pc.DataField.Caption, c.Value
            ArsRowEnd
        End If
    Next c
    ArsPullEnd
    Application.StatusBar = False
End Sub


Private Function ArsSrcMembers(ByVal f As String) As Variant
    Dim pf As Object, it As Object, s As String
    If arSrc = "demo" Then
        If f = "Ay" Then ArsSrcMembers = Split(ArsDemoMonths(), ";")
        Exit Function
    End If
    Set pf = arPt.CubeFields(arTech).PivotFields(1)
    For Each it In pf.PivotItems
        s = s & IIf(Len(s) > 0, vbLf, "") & it.Caption
    Next it
    ArsSrcMembers = Split(s, vbLf)
End Function


Private Function ArsSrcGetPage(ByVal f As String) As String
    If arSrc = "demo" Then
        ArsSrcGetPage = ardPageAy
    Else
        ArsSrcGetPage = KupCurrent(arPt.CubeFields(arTech))
        If Len(ArsSrcGetPage) = 0 Or InStr(1, ArsSrcGetPage, "[All]", vbTextCompare) > 0 Then ArsSrcGetPage = TX("T\u00FCm\u00FC")
    End If
End Function


Private Sub ArsSrcSetPage(ByVal f As String, ByVal v As String)
    Dim m As String
    If arSrc = "demo" Then
        ardPageAy = v
    Else
        m = KupApplyOne(arPt, arTech, v)
        If Len(m) > 0 Then Err.Raise 1004, , m
    End If
End Sub


Private Sub ArsSrcPull()
    If arSrc = "demo" Then ArsDemoPull Else ArsPullPivot arPt
End Sub


' ---------- Yili arsivle (JS: arsYearArchive) ----------
Private Function ArsYearZaman(ByVal i As Long) As String
    If arSrc = "demo" Then
        ArsYearZaman = "2026-12-31 18:" & Format$(30 + i, "00") & ":00"
    Else
        ArsYearZaman = ArsNow()
    End If
End Function


Private Sub ArsYearArchive(ByVal f As String, ByVal yr As Long)
    Dim mem As Variant, sel() As String, n As Long, i As Long, keep As String, sm As Object, smK() As String, smV() As Double, nS As Long
    Dim j As Long, k As Long, tot As Object, tV() As Double, nm As Long, ix() As Long, allM As String, en As Long, ed As String
    aryN = 0
    arcCnt = 0
    aryOk = False
    aryErr = ""
    mem = ArsSrcMembers(f)
    ReDim sel(1 To UBound(mem) + 2)
    For i = 0 To UBound(mem)
        If Not IsNull(ArsYearOf(CStr(mem(i)))) Then
            If ArsYearOf(CStr(mem(i))) = yr Then
                n = n + 1
                sel(n) = CStr(mem(i))
            End If
        End If
    Next i
    If n = 0 Then
        aryErr = T2(TX("Bu y\u0131la ait ay bulunamad\u0131."), "No months found for this year.")
        Exit Sub
    End If
    keep = ArsSrcGetPage(f)
    ReDim aryUye(1 To n)
    ReDim aryRun(1 To n)
    ReDim arySat(1 To n)
    ReDim aryYeni(1 To n)
    ReDim aryDeg(1 To n)
    ReDim aryKal(1 To n)
    Set sm = ArsMapNew()
    ReDim smK(1 To 16)
    ReDim smV(1 To 16)
    On Error GoTo Fail
    For i = 1 To n
        ArsSrcSetPage f, sel(i)
        ArsSrcPull
        ArsApply ArsYearZaman(i - 1), "yil_arsiv"
        aryN = i
        aryUye(i) = sel(i)
        aryRun(i) = arResRun
        arySat(i) = arResSatir
        aryYeni(i) = arResYeni
        aryDeg(i) = arResDeg
        aryKal(i) = arResKal
        For j = 1 To arNV
            If ArsMapHas(sm, arVM(j)) Then
                k = ArsMapGet(sm, arVM(j))
            Else
                nS = nS + 1
                If nS > UBound(smK) Then
                    ReDim Preserve smK(1 To nS * 2)
                    ReDim Preserve smV(1 To nS * 2)
                End If
                k = nS
                ArsMapSet sm, arVM(j), k
                smK(k) = arVM(j)
            End If
            smV(k) = smV(k) + arVV(j)
        Next j
    Next i
    For i = 1 To n
        allM = allM & IIf(i > 1, ";", "") & sel(i)
    Next i
    ArsSrcSetPage f, allM
    ArsSrcPull
    ReDim tV(1 To nS + arNV + 1)
    For j = 1 To arNV
        If ArsMapHas(sm, arVM(j)) Then
            k = ArsMapGet(sm, arVM(j))
        Else
            nS = nS + 1
            If nS > UBound(smK) Then
                ReDim Preserve smK(1 To nS * 2)
                ReDim Preserve smV(1 To nS * 2)
            End If
            k = nS
            ArsMapSet sm, arVM(j), k
            smK(k) = arVM(j)
        End If
        tV(k) = tV(k) + arVV(j)
    Next j
    ArsIdxFill ix, nS
    ArsSortIdx smK, ix, nS
    arcCnt = nS
    ReDim arcM(1 To nS + 1)
    ReDim arcA(1 To nS + 1)
    ReDim arcY(1 To nS + 1)
    ReDim arcOk(1 To nS + 1)
    aryOk = True
    For i = 1 To nS
        k = ix(i)
        arcM(i) = smK(k)
        arcA(i) = smV(k)
        arcY(i) = tV(k)
        arcOk(i) = (Abs(arcA(i) - arcY(i)) <= 0.000001 * IIf(Abs(arcY(i)) > 1, Abs(arcY(i)), 1))
        If Not arcOk(i) Then aryOk = False
    Next i
    ArsSrcSetPage f, keep
    Exit Sub
Fail:
    en = Err.Number
    ed = Err.Description
    On Error Resume Next
    ArsSrcSetPage f, keep
    On Error GoTo 0
    Err.Raise en, , ed
End Sub


' ---------- Demo senaryosu (JS: ARS_DEMO_STEPS) ----------
Private Sub ArsTr(ByVal s As String)
    arTrace = arTrace & s & vbLf
End Sub


Private Function ArsStepName(ByVal i As Long) As String
    Select Case i
        Case 1: ArsStepName = T2(TX("K\u00FCp bug\u00FCn: 2024, 2025, 2026"), "The cube today: 2024, 2025, 2026")
        Case 2: ArsStepName = T2(TX("Ay sonu d\u00FCzeltmesi: iki b\u00F6lgede adet de\u011Fi\u015Fti"), "Month-end correction: units changed in two regions")
        Case 3: ArsStepName = T2(TX("Y\u0131l kapanmadan 2024 ay ay ar\u015Fivlenir"), "Before year-end, 2024 is archived month by month")
        Case 4: ArsStepName = T2(TX("Y\u0131lba\u015F\u0131: k\u00FCp 2024'\u00FC sildi, Ocak 2027 geldi"), "New year: the cube dropped 2024, January 2027 arrived")
        Case 5: ArsStepName = T2(TX("Rapor: 2024 ar\u015Fivden geri gelir"), "Report: 2024 comes back from the archive")
    End Select
End Function


Private Function ArsStepTime(ByVal i As Long) As String
    ArsStepTime = Choose(i, "2026-12-01 09:00:00", "2026-12-31 18:00:00", "2026-12-31 18:30:00", "2027-01-02 09:00:00", "2027-01-02 09:05:00")
End Function


Private Function ArsRunLine() As String
    ArsRunLine = T2(Format$(arResSatir, "#,##0") & TX(" de\u011Fer okundu: ") & arResYeni & " yeni, " & arResDeg & TX(" de\u011Fi\u015Fen, ") & arResKal & " kaynaktan kalkan, " & arResGeri & " geri gelen.", _
        Format$(arResSatir, "#,##0") & " values read: " & arResYeni & " new, " & arResDeg & " changed, " & arResKal & " removed at source, " & arResGeri & " returned.")
End Function


Private Sub ArsTraceRun(ByVal stepId As Long)
    ArsTr "ADIM|" & stepId & "|" & arResRun & "|" & arResSatir & "|" & arResYeni & "|" & arResDeg & "|" & arResKal & "|" & arResGeri & "|" & arFtext
End Sub


' Demo: adimlari sirayla calistirir; ws verilirse sonucu sayfaya yazar
Private Sub ArsDemoSteps(ByVal ws As Object, ByRef r As Long)
    Dim s As Long, i As Long, j As Long, g As Variant, a() As Variant, n As Long
    ArsDemoInit
    arSrc = "demo"
    arTrace = ""
    arDemoBk = 0
    For s = 1 To 5
        If s >= 2 Then ArsDemoReopen (s <= 4)
        If s >= 2 And s <= 4 Then arDemoBk = arDemoBk + 1
        If Not ws Is Nothing Then
            r = r + 2
            ws.Cells(r, 1).Value = "'" & s & ". " & ArsStepName(s)
            ws.Cells(r, 1).Font.Bold = True
            ws.Cells(r, 6).Value = "'" & ArsStepTime(s)
            If s >= 2 And s <= 4 Then
                r = r + 1
                ws.Cells(r, 1).Value = "'" & T2(TX("\u00D6nce ar\u015Fivin yede\u011Fi al\u0131nd\u0131 (") & arDemoBk & ". yedek)" & IIf(arBk = "mem", "", ": " & arBackup) & ".", "The archive was backed up first (backup " & arDemoBk & ")" & IIf(arBk = "mem", "", ": " & arBackup) & ".")
            End If
        End If
        Select Case s
            Case 1, 2, 4
                If s = 2 Then ardVer = 2
                If s = 4 Then
                    ardFrom = 2025
                    ardTo = 2027
                    ardLast = 1
                End If
                ArsDemoPull
                ArsApply ArsStepTime(s), "guncelle"
                ArsTraceRun s
                If Not ws Is Nothing Then
                    r = r + 1
                    ws.Cells(r, 1).Value = "'" & ArsRunLine()
                    If arResDeg > 0 Then r = ArsWriteChanges(ws, r, arResRun)
                    If arResKal > 0 Then
                        r = r + 1
                        ws.Cells(r, 1).Value = "'" & T2(arResKal & TX(" de\u011Fer k\u00FCpten kalkt\u0131: silinmedi, ""kaynakta yok"" diye i\u015Faretlendi."), arResKal & " values left the cube: not deleted, flagged as ""not in source"".")
                    End If
                End If
            Case 3
                ardLay = "yil"
                ArsYearArchive "Ay", 2024
                ardLay = "ana"
                g = ""
                For i = 1 To arcCnt
                    g = g & IIf(i > 1, ";", "") & arcM(i) & "=" & ArsNumTxt(arcA(i)) & "/" & ArsNumTxt(arcY(i))
                Next i
                ArsTr "YIL|2024|" & aryN & "|" & IIf(aryOk, "true", "false") & "|" & g
                For i = 1 To aryN
                    ArsTr "AY|" & aryUye(i) & "|" & aryRun(i) & "|" & arySat(i) & "|" & aryYeni(i) & "|" & aryDeg(i) & "|" & aryKal(i)
                Next i
                If Not ws Is Nothing Then r = ArsWriteYear(ws, r, 2024)
            Case 5
                ArsReport TX("Sat\u0131\u015F k\u00FCp\u00FC (demo)")
                ArsTr "RAPOR|" & arpN & "|" & arpLive & "|" & arpArc
                For i = 1 To aryyN
                    g = ""
                    For j = 1 To arpNM
                        g = g & IIf(j > 1, ";", "") & ArsNumTxt(Int(aryyTop(i, j) + 0.5))
                    Next j
                    ArsTr "RYIL|" & ArsNumTxt(aryyYil(i)) & "|" & aryyKay(i) & "|" & aryySat(i) & "|" & g
                Next i
                If Not ws Is Nothing Then r = ArsWriteReport(ws, r + 1, 24)
        End Select
    Next s
End Sub


' Esitlik testi icin: gunluk ve ozet (yalniz bellek deposu)
Private Sub ArsTraceTail()
    Dim i As Long, k() As String, ix() As Long, a As Long, aktif As Long
    ReDim k(1 To argN + 1)
    For i = 1 To argN
        k(i) = Format$(argRun(i), "0000000000") & ChrW(1) & arkRk(argSid(i)) & ChrW(1) & argOl(i) & ChrW(1) & argTur(i)
    Next i
    ArsIdxFill ix, argN
    ArsSortIdx k, ix, argN
    For i = 1 To argN
        a = ix(i)
        ArsTr "GUNLUK|" & argRun(a) & "|" & Replace(Replace(arkRk(argSid(a)), ArsRS(), " | "), ArsFS(), "=") & "|" & argOl(a) & "|" & ArsNumTxt(argEs(a)) & "|" & ArsNumTxt(argYe(a)) & "|" & argTur(a)
    Next i
    For i = 1 To arsN
        If arsDu(i) = "aktif" Then aktif = aktif + 1
    Next i
    ArsTr "OZET|" & arrN & "|" & arsN & "|" & aktif & "|" & (arsN - aktif) & "|" & argN
End Sub


' ---------- Sayfaya yazim ----------
Private Function ArsSheet(ByVal wb As Object, ByVal nm As String) As Object
    Dim ws As Object
    Set ws = FindInBook(wb.Worksheets(1), nm)
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = nm
    Else
        ws.Cells.Clear
    End If
    Set ArsSheet = ws
End Function


Private Function ArsWriteChanges(ByVal ws As Object, ByVal r As Long, ByVal run As Long) As Long
    Dim i As Long, k() As String, ix() As Long, n As Long, a As Long, r0 As Long, idx() As Long, rs As Variant
    r = r + 1
    HeaderRowAt ws, r, 1, Array(T2(TX("Kay\u0131t"), "Record"), T2(TX("\u00D6l\u00E7\u00FC"), "Measure"), T2("Eski", "Old"), T2("Yeni", "New"))
    r0 = r
    If arBk = "mem" Then
        ReDim k(1 To argN + 1)
        ReDim idx(1 To argN + 1)
        For i = 1 To argN
            If argRun(i) = run And argTur(i) = "degisti" Then
                n = n + 1
                k(n) = arkRk(argSid(i)) & ChrW(1) & argOl(i)
                idx(n) = i
            End If
        Next i
        ArsIdxFill ix, n
        ArsSortIdx k, ix, n
        For i = 1 To n
            a = idx(ix(i))
            r = r + 1
            ws.Cells(r, 1).Value = "'" & Replace(Replace(arkRk(argSid(a)), ArsRS(), " | "), ArsFS(), " = ")
            ws.Cells(r, 2).Value = "'" & argOl(a)
            ws.Cells(r, 3).Value = argEs(a)
            ws.Cells(r, 4).Value = argYe(a)
        Next i
    Else
        rs = ArsRows("SELECT a.rkey, g.olcu, g.eski, g.yeni FROM arsiv_gunluk AS g INNER JOIN arsiv_anahtar AS a ON a.sid = g.sid WHERE g.run_id = ? AND g.tur = 'degisti' ORDER BY a.sid, g.olcu", Array(run))
        If IsArray(rs) Then
            For i = 0 To UBound(rs, 2)
                r = r + 1
                ws.Cells(r, 1).Value = "'" & Replace(Replace(CStr(rs(0, i)), ArsRS(), " | "), ArsFS(), " = ")
                ws.Cells(r, 2).Value = "'" & rs(1, i)
                ws.Cells(r, 3).Value = rs(2, i)
                ws.Cells(r, 4).Value = rs(3, i)
            Next i
        End If
    End If
    If r > r0 Then ArsFmtNum ws.Range(ws.Cells(r0 + 1, 3), ws.Cells(r, 4))
    ArsWriteChanges = r
End Function


Private Function ArsWriteYear(ByVal ws As Object, ByVal r As Long, ByVal yr As Long) As Long
    Dim i As Long
    r = r + 1
    If Len(aryErr) > 0 Then
        ws.Cells(r, 1).Value = "'" & aryErr
        ArsWriteYear = r
        Exit Function
    End If
    ws.Cells(r, 1).Value = "'" & T2(yr & ": " & aryN & TX(" ay tek tek \u00E7ekildi ve ar\u015Five yaz\u0131ld\u0131. Aylar\u0131n toplam\u0131 y\u0131l\u0131n toplam\u0131yla ") & IIf(aryOk, "tutuyor.", "TUTMUYOR."), _
        yr & ": " & aryN & " months pulled one by one and archived. Monthly totals " & IIf(aryOk, "match", "DO NOT match") & " the year total.")
    r = r + 1
    HeaderRowAt ws, r, 1, Array(T2(TX("\u00D6l\u00E7\u00FC"), "Measure"), T2(TX("Aylar\u0131n toplam\u0131"), "Sum of months"), T2(TX("Y\u0131l toplam\u0131"), "Year total"), T2("Fark", "Difference"), T2("Durum", "Status"))
    For i = 1 To arcCnt
        r = r + 1
        ws.Cells(r, 1).Value = "'" & arcM(i)
        ws.Cells(r, 2).Value = arcA(i)
        ws.Cells(r, 3).Value = arcY(i)
        ws.Cells(r, 4).Value = arcA(i) - arcY(i)
        ws.Cells(r, 5).Value = "'" & IIf(arcOk(i), T2("Tutuyor", "Matches"), T2("Tutmuyor", "Mismatch"))
        ArsFmtNum ws.Range(ws.Cells(r, 2), ws.Cells(r, 4))
    Next i
    ArsWriteYear = r
End Function


' Rapor: yillar tablosu + satirlar (limit > 0 ise arsivden gelenler onde, ilk limit satir)
Private Function ArsWriteReport(ByVal ws As Object, ByVal r As Long, ByVal limit As Long) As Long
    Dim i As Long, j As Long, c As Long, hdr() As Variant, ord() As Long, n As Long, k As Long, data() As Variant, r0 As Long
    ws.Cells(r, 1).Value = "'" & T2(TX("K\u00FCpteki y\u0131llar: ") & IIf(Len(arpLive) > 0, Replace(arpLive, ",", ", "), "-") & TX(". Yaln\u0131z ar\u015Fivde kalan y\u0131llar: ") & IIf(Len(arpArc) > 0, Replace(arpArc, ",", ", "), "yok") & ". " & Format$(arpN, "#,##0") & TX(" sat\u0131r."), _
        "Years in the cube: " & IIf(Len(arpLive) > 0, Replace(arpLive, ",", ", "), "-") & ". Years only in the archive: " & IIf(Len(arpArc) > 0, Replace(arpArc, ",", ", "), "none") & ". " & Format$(arpN, "#,##0") & " rows.")
    r = r + 2
    ws.Cells(r, 1).Value = "'" & T2(TX("Y\u0131llara g\u00F6re"), "By year")
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1
    ReDim hdr(0 To 2 + arpNM)
    hdr(0) = T2(TX("Y\u0131l"), "Year")
    hdr(1) = T2("Kaynak", "Source")
    hdr(2) = T2(TX("Sat\u0131r"), "Rows")
    For j = 1 To arpNM
        hdr(2 + j) = arpM(j)
    Next j
    HeaderRowAt ws, r, 1, hdr
    For i = 1 To aryyN
        r = r + 1
        ws.Cells(r, 1).Value = "'" & IIf(IsNull(aryyYil(i)), "?", CStr(aryyYil(i)))
        ws.Cells(r, 2).Value = "'" & ArsKayTxt(aryyKay(i))
        ws.Cells(r, 3).Value = aryySat(i)
        For j = 1 To arpNM
            ws.Cells(r, 3 + j).Value = aryyTop(i, j)
        Next j
        ArsFmtNum ws.Range(ws.Cells(r, 4), ws.Cells(r, 3 + arpNM))
    Next i
    r = r + 2
    ws.Cells(r, 1).Value = "'" & T2(TX("Sat\u0131rlar"), "Rows") & IIf(limit > 0 And arpN > limit, T2(" (ilk " & limit & TX(", ar\u015Fivden gelenler \u00F6nde)"), " (first " & limit & ", archived first)"), "")
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1
    ReDim hdr(0 To arpNF + arpNM + 1)
    For j = 1 To arpNF
        hdr(j - 1) = arpF(j - 1)
    Next j
    For j = 1 To arpNM
        hdr(arpNF + j - 1) = arpM(j)
    Next j
    hdr(arpNF + arpNM) = T2("Kaynak", "Source")
    hdr(arpNF + arpNM + 1) = T2(TX("Ar\u015Five giri\u015F"), "Archived on")
    HeaderRowAt ws, r, 1, hdr
    r0 = r
    ' Sira: arsivden gelenler, sonra kupten gelenler
    ReDim ord(1 To arpN + 1)
    For i = 1 To arpN
        If arpKay(i) = TX("Ar\u015Fiv") Then
            n = n + 1
            ord(n) = i
        End If
    Next i
    If limit = 0 Then n = 0
    For i = 1 To arpN
        If limit = 0 Or arpKay(i) <> TX("Ar\u015Fiv") Then
            n = n + 1
            ord(n) = i
        End If
    Next i
    If limit > 0 And n > limit Then n = limit
    If n > 0 Then
        ReDim data(1 To n, 1 To arpNF + arpNM + 2)
        For i = 1 To n
            k = ord(i)
            For c = 1 To arpNF
                data(i, c) = arpV(k, c)
            Next c
            For c = 1 To arpNM
                data(i, arpNF + c) = arpV(k, arpNF + c)
            Next c
            data(i, arpNF + arpNM + 1) = ArsKayTxt(arpKay(k))
            data(i, arpNF + arpNM + 2) = arpGir(k)
        Next i
        ' Alan degerleri metin kalir (2024 sayiya, 2024-01 tarihe donmesin)
        ws.Range(ws.Cells(r + 1, 1), ws.Cells(r + n, arpNF)).NumberFormat = "@"
        ws.Range(ws.Cells(r + 1, arpNF + arpNM + 1), ws.Cells(r + n, arpNF + arpNM + 2)).NumberFormat = "@"
        ws.Range(ws.Cells(r + 1, 1), ws.Cells(r + n, arpNF + arpNM + 2)).Value = data
        ArsFmtNum ws.Range(ws.Cells(r + 1, arpNF + 1), ws.Cells(r + n, arpNF + arpNM))
        r = r + n
    End If
    If limit = 0 And n > 0 Then
        On Error Resume Next
        ws.Range(ws.Cells(r0, 1), ws.Cells(r, arpNF + arpNM + 2)).AutoFilter
        Err.Clear
        On Error GoTo 0
    End If
    ArsWriteReport = r
End Function


' Sayi bicimi: tam sayilar "#,##0", kesirliler "#,##0.##" (sondaki ayirici gorunmesin)
Private Sub ArsFmtNum(ByVal rg As Object)
    Dim c As Object
    For Each c In rg.Cells
        If VarType(c.Value) = vbDouble Then
            If c.Value = Int(c.Value) Then
                c.NumberFormat = "#,##0"
            Else
                c.NumberFormat = "#,##0.##"
            End If
        End If
    Next c
End Sub


' Sutun genislikleri: A uzun cumleler icin sabit, digerleri icerige gore (en cok 40)
Private Sub ArsFitCols(ByVal ws As Object)
    Dim c As Long
    On Error Resume Next
    ws.Columns(1).ColumnWidth = 30
    For c = 2 To 20
        ws.Columns(c).AutoFit
        If ws.Columns(c).ColumnWidth > 40 Then
            ws.Columns(c).ColumnWidth = 40
        End If
    Next c
    Err.Clear
    On Error GoTo 0
End Sub


Private Function ArsKayTxt(ByVal k As String) As String
    If k = TX("Ar\u015Fiv") Then ArsKayTxt = T2(TX("Ar\u015Fiv"), "Archive") Else ArsKayTxt = T2(TX("K\u00FCp"), "Cube")
End Function


Private Sub ArsSheetTitle(ByVal ws As Object, ByVal t As String, ByVal sub1 As String)
    On Error Resume Next
    ws.Range("A1").Value = "'" & t
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = "'" & sub1
    ws.Columns(1).ColumnWidth = 18
    Err.Clear
    On Error GoTo 0
End Sub


' ---------- Komutlar ----------
' Kup paneli "Uygula ve guncelle" sonrasi: paneldeki kuplere bagli her PivotTable arsive yazilir (once tek yedek)
Private Function ArsAfterApply(ByVal wb As Object, ByVal conns As String) As String
    Dim sh As Object, pt As Object, n As Long, tS As Long, tY As Long, tD As Long, tK As Long, tG As Long, opened As Boolean
    On Error GoTo Fail
    For Each sh In wb.Worksheets
        For Each pt In sh.PivotTables
            If KupIsOlap(pt) Then
                If InStr(vbLf & conns, vbLf & KupConn(pt) & vbLf) > 0 Then
                    If Not opened Then
                        If Not ArsOpen(ArsFolder(), False) Then
                            ArsAfterApply = T2(TX("Ar\u015Five yaz\u0131lamad\u0131: "), "Could not archive: ") & arErr
                            Exit Function
                        End If
                        opened = True
                    End If
                    ArsPullPivot pt
                    ArsApply ArsNow(), "guncelle"
                    n = n + 1
                    tS = tS + arResSatir
                    tY = tY + arResYeni
                    tD = tD + arResDeg
                    tK = tK + arResKal
                    tG = tG + arResGeri
                End If
            End If
        Next pt
    Next sh
    ArsClose
    If n = 0 Then Exit Function
    ArsAfterApply = T2(TX("Ar\u015Fiv: ") & n & TX(" PivotTable yaz\u0131ld\u0131. ") & Format$(tS, "#,##0") & TX(" de\u011Fer: ") & tY & " yeni, " & tD & TX(" de\u011Fi\u015Fen, ") & tK & " kaynaktan kalkan, " & tG & " geri gelen.", _
        "Archive: " & n & " PivotTables written. " & Format$(tS, "#,##0") & " values: " & tY & " new, " & tD & " changed, " & tK & " removed at source, " & tG & " returned.") & _
        IIf(Len(arBackup) > 0, " " & T2(TX("\u00D6nce yedek al\u0131nd\u0131: "), "Backed up first: ") & arBackup, "")
    Exit Function
Fail:
    ArsAfterApply = T2(TX("Ar\u015Five yaz\u0131lamad\u0131: "), "Could not archive: ") & Err.Description
    Err.Clear
    ArsClose
    Application.StatusBar = False
End Function


' Panelde secili satirin PivotTable'i
Private Function ArsPanelPivot(ByRef conn As String, ByRef tech As String) As Object
    Dim ws As Object, r As Long, sh As Object, pt As Object
    Set ws = Application.ActiveSheet
    If ws.Name <> "Kup_Panel" Then Exit Function
    r = Application.ActiveCell.Row
    If r < 6 Or Len(CStr(ws.Cells(r, 3).Value)) = 0 Then Exit Function
    conn = CStr(ws.Cells(r, 1).Value)
    tech = CStr(ws.Cells(r, 3).Value)
    For Each sh In Application.ActiveWorkbook.Worksheets
        For Each pt In sh.PivotTables
            If KupIsOlap(pt) Then
                If KupConn(pt) = conn Then
                    Set ArsPanelPivot = pt
                    Exit Function
                End If
            End If
        Next pt
    Next sh
End Function


Public Sub G_ArsYil()
    Dim pt As Object, conn As String, tech As String, cf As Object, oldOr As Long, oldPos As Long, mem As Variant, i As Long, ys As String, y As Variant, ans As String, yr As Long, ws As Object, r As Long, minY As Long
    On Error GoTo Fail
    Set pt = ArsPanelPivot(conn, tech)
    If pt Is Nothing Then
        Say T2(TX("K\u00FCp filtre panelinde ay alan\u0131n\u0131n sat\u0131r\u0131n\u0131 se\u00E7, sonra Y\u0131l\u0131 ar\u015Fivle'ye bas."), "On the cube filter panel, select the month field's row, then press Archive a year.")
        Exit Sub
    End If
    Set cf = pt.CubeFields(tech)
    oldOr = cf.Orientation
    If oldOr <> 0 Then oldPos = cf.Position
    Application.ScreenUpdating = False
    If oldOr <> 3 Then cf.Orientation = 3
    arSrc = "pivot"
    Set arPt = pt
    arTech = tech
    mem = ArsSrcMembers(tech)
    For i = 0 To UBound(mem)
        y = ArsYearOf(CStr(mem(i)))
        If Not IsNull(y) Then
            If InStr("," & ys & ",", "," & y & ",") = 0 Then ys = ys & IIf(Len(ys) > 0, ",", "") & y
            If minY = 0 Or y < minY Then minY = y
        End If
    Next i
    If Len(ys) = 0 Then
        ArsRestoreField cf, oldOr, oldPos
        Application.ScreenUpdating = True
        Say T2(TX("Bu alan\u0131n de\u011Ferlerinde y\u0131l bulunamad\u0131. Ay alan\u0131n\u0131 se\u00E7 (\u00F6r. 2024-01, Ocak 2024)."), "No year found in this field's values. Select the month field (e.g. 2024-01, January 2024).")
        Exit Sub
    End If
    Application.ScreenUpdating = True
    If Not AskTextUI(T2(TX("Hangi y\u0131l ay ay ar\u015Fivlensin? Bu alandaki y\u0131llar: "), "Which year should be archived month by month? Years in this field: ") & Replace(ys, ",", ", "), CStr(minY), ans) Then
        ArsRestoreField cf, oldOr, oldPos
        Exit Sub
    End If
    If Not IsNumeric(Trim$(ans)) Then
        ArsRestoreField cf, oldOr, oldPos
        Exit Sub
    End If
    yr = CLng(Trim$(ans))
    Application.ScreenUpdating = False
    Application.Cursor = 2
    If Not ArsOpen(ArsFolder(), False) Then
        ArsRestoreField cf, oldOr, oldPos
        Application.Cursor = -4143
        Application.ScreenUpdating = True
        Say T2(TX("Ar\u015Fiv a\u00E7\u0131lamad\u0131: "), "Could not open the archive: ") & arErr
        Exit Sub
    End If
    ArsYearArchive tech, yr
    ArsClose
    ArsRestoreField cf, oldOr, oldPos
    Set ws = ArsSheet(Application.ActiveWorkbook, T2(TX("Ar\u015Fiv y\u0131l\u0131"), "Archive year"))
    ArsSheetTitle ws, T2(TX("Y\u0131l\u0131 ar\u015Fivle: "), "Archive a year: ") & yr, conn & IIf(Len(arBackup) > 0, TX(" \u00B7 ") & T2(TX("\u00D6nce yedek al\u0131nd\u0131: "), "Backed up first: ") & arBackup, "")
    r = ArsWriteYear(ws, 3, yr)
    r = r + 2
    HeaderRowAt ws, r, 1, Array(T2("Ay", "Month"), T2(TX("\u00C7al\u0131\u015Ft\u0131rma"), "Run"), T2("Okunan", "Read"), T2("Yeni", "New"), T2(TX("De\u011Fi\u015Fen"), "Changed"), T2("Kalkan", "Removed"))
    For i = 1 To aryN
        r = r + 1
        ws.Cells(r, 1).Value = "'" & aryUye(i)
        ws.Cells(r, 2).Value = aryRun(i)
        ws.Cells(r, 3).Value = arySat(i)
        ws.Cells(r, 4).Value = aryYeni(i)
        ws.Cells(r, 5).Value = aryDeg(i)
        ws.Cells(r, 6).Value = aryKal(i)
    Next i
    Application.Cursor = -4143
    Application.ScreenUpdating = True
    ArsFitCols ws
    ws.Activate
    If Len(aryErr) > 0 Then Say aryErr
    Exit Sub
Fail:
    ArsClose
    On Error Resume Next
    If Not cf Is Nothing Then ArsRestoreField cf, oldOr, oldPos
    Application.Cursor = -4143
    Application.ScreenUpdating = True
    Application.StatusBar = False
    On Error GoTo 0
    Oops
End Sub


Private Sub ArsRestoreField(ByVal cf As Object, ByVal oldOr As Long, ByVal oldPos As Long)
    On Error Resume Next
    If cf.Orientation <> oldOr Then
        cf.Orientation = oldOr
        If oldOr <> 0 And oldPos > 0 Then cf.Position = oldPos
    End If
    Err.Clear
    On Error GoTo 0
End Sub


' Okuma isleri (rapor, analiz) arsiv yoksa dosya kurmaz ve yedek almaz
Private Function ArsOpenRead() As Boolean
    Dim f As String
    f = ArsFolder()
    If ArsHasAdo() Then
        If Not ArsExists(f & "\otopano_arsiv.sqlite") And Not ArsExists(f & "\otopano_arsiv.accdb") Then
            arErr = ""
            Exit Function
        End If
    End If
    arSkipBk = True
    ArsOpenRead = ArsOpen(f, False)
    arSkipBk = False
End Function


Public Sub G_ArsRapor()
    Dim kup As String, conn As String, tech As String, pt As Object, ws As Object, r As Long
    On Error GoTo Fail
    Set pt = ArsPanelPivot(conn, tech)
    If Not ArsOpenRead() Then
        If Len(arErr) > 0 Then
            Say T2(TX("Ar\u015Fiv a\u00E7\u0131lamad\u0131: "), "Could not open the archive: ") & arErr
        Else
            Say T2(TX("Ar\u015Fivde hen\u00FCz \u00E7ekim yok. K\u00FCp panelinde Uygula ve g\u00FCncelle'ye bast\u0131\u011F\u0131nda ar\u015Fiv kendili\u011Finden dolar."), "The archive has no pulls yet. It fills itself when you press Apply and update on the cube panel.")
        End If
        Exit Sub
    End If
    If Len(conn) > 0 Then kup = conn Else kup = ArsLastCube()
    If Len(kup) = 0 Or Not ArsReport(kup) Then
        ArsClose
        Say T2(TX("Ar\u015Fivde hen\u00FCz \u00E7ekim yok. K\u00FCp panelinde Uygula ve g\u00FCncelle'ye bast\u0131\u011F\u0131nda ar\u015Fiv kendili\u011Finden dolar."), "The archive has no pulls yet. It fills itself when you press Apply and update on the cube panel.")
        Exit Sub
    End If
    ArsClose
    Application.ScreenUpdating = False
    Set ws = ArsSheet(Application.ActiveWorkbook, T2(TX("Ar\u015Fiv raporu"), "Archive report"))
    ArsSheetTitle ws, T2(TX("Ar\u015Fiv raporu: "), "Archive report: ") & kup, T2(TX("K\u00FCpteki y\u0131llar ile yaln\u0131z ar\u015Fivde kalan eski y\u0131llar birlikte. Kaynak s\u00FCtunu sat\u0131r\u0131n nereden geldi\u011Fini s\u00F6yler."), "Years in the cube together with older years kept only in the archive. The Source column tells where each row comes from.")
    r = ArsWriteReport(ws, 4, 0)
    Application.ScreenUpdating = True
    ArsFitCols ws
    ws.Activate
    Exit Sub
Fail:
    ArsClose
    Application.ScreenUpdating = True
    Oops
End Sub


' Analizler (SQLite: CTE ve pencere fonksiyonlari). Sorgular HTML'dekiyle ayni metin.
Private Function ArsQuerySql(ByVal i As Long) As String
    Dim L As String
    L = vbLf
    Select Case i
        Case 1
            ArsQuerySql = "WITH son AS (" & L & "  SELECT a.yil, s.olcu, s.deger," & L & TX("         CASE s.durum WHEN 'aktif' THEN 'K\u00FCp' ELSE 'Ar\u015Fiv' END AS kaynak") & L & "  FROM arsiv_satir s JOIN arsiv_anahtar a ON a.sid = s.sid" & L & "  WHERE a.kup = :kup AND a.duzen = :duzen" & L & ")" & L & _
                "SELECT yil, olcu, kaynak, COUNT(*) AS satir, ROUND(SUM(deger), 2) AS toplam" & L & "FROM son GROUP BY yil, olcu, kaynak ORDER BY yil, olcu, kaynak"
        Case 2
            ArsQuerySql = "WITH donemsel AS (" & L & "  SELECT b.deger AS donem, s.olcu, SUM(s.deger) AS toplam" & L & "  FROM arsiv_satir s" & L & "  JOIN arsiv_anahtar a ON a.sid = s.sid" & L & "  JOIN arsiv_boyut b ON b.sid = a.sid AND b.alan = :alan" & L & "  WHERE a.kup = :kup AND a.duzen = :duzen" & L & "  GROUP BY b.deger, s.olcu" & L & ")" & L & _
                "SELECT donem, olcu, toplam," & L & "       toplam - LAG(toplam) OVER w AS fark," & L & "       ROUND(100.0 * (toplam - LAG(toplam) OVER w) / LAG(toplam) OVER w, 1) AS yuzde" & L & "FROM donemsel" & L & "WINDOW w AS (PARTITION BY olcu ORDER BY donem)" & L & "ORDER BY olcu, donem"
        Case 3
            ArsQuerySql = "WITH donemsel AS (" & L & "  SELECT a.yil, b.deger AS donem, s.olcu, SUM(s.deger) AS toplam" & L & "  FROM arsiv_satir s" & L & "  JOIN arsiv_anahtar a ON a.sid = s.sid" & L & "  JOIN arsiv_boyut b ON b.sid = a.sid AND b.alan = :alan" & L & "  WHERE a.kup = :kup AND a.duzen = :duzen" & L & "  GROUP BY a.yil, b.deger, s.olcu" & L & ")" & L & _
                "SELECT yil, donem, olcu, toplam," & L & "       SUM(toplam) OVER (PARTITION BY olcu, yil ORDER BY donem) AS yil_ici_kumulatif," & L & "       RANK() OVER (PARTITION BY olcu, yil ORDER BY toplam DESC) AS yil_ici_sira" & L & "FROM donemsel ORDER BY olcu, yil, donem"
        Case 4
            ArsQuerySql = "WITH g AS (" & L & "  SELECT run_id," & L & "         SUM(tur = 'degisti') AS degisti, SUM(tur = 'kalkti') AS kalkti, SUM(tur = 'geri_geldi') AS geri_geldi" & L & "  FROM arsiv_gunluk GROUP BY run_id" & L & ")" & L & _
                "SELECT c.run_id, c.zaman, c.kup, c.tur, c.filtreler, c.satir, c.yeni," & L & "       COALESCE(g.degisti, 0) AS degisti, COALESCE(g.kalkti, 0) AS kalkti, COALESCE(g.geri_geldi, 0) AS geri_geldi" & L & "FROM arsiv_calisma c LEFT JOIN g ON g.run_id = c.run_id" & L & "ORDER BY c.run_id"
        Case 5
            ArsQuerySql = "SELECT g.zaman, g.run_id, replace(replace(a.rkey, char(30), ' | '), char(31), ' = ') AS kayit, g.olcu, g.eski, g.yeni," & L & "       ROUND(g.yeni - g.eski, 2) AS fark" & L & "FROM arsiv_gunluk g JOIN arsiv_anahtar a ON a.sid = g.sid" & L & "WHERE g.tur = 'degisti' ORDER BY g.run_id, kayit, g.olcu"
    End Select
End Function


Private Function ArsQueryName(ByVal i As Long) As String
    ArsQueryName = Choose(i, T2(TX("Y\u0131l ve kayna\u011Fa g\u00F6re toplam (CTE)"), "Totals by year and source (CTE)"), T2(TX("D\u00F6nemden d\u00F6neme de\u011Fi\u015Fim (LAG)"), "Period-over-period change (LAG)"), _
        T2(TX("Y\u0131l i\u00E7i k\u00FCm\u00FClatif (SUM OVER)"), "Year-to-date running total (SUM OVER)"), T2(TX("\u00C7al\u0131\u015Ft\u0131rma g\u00FCnl\u00FC\u011F\u00FC"), "Run log"), T2(TX("De\u011Fer de\u011Fi\u015Fiklikleri (eski \u2192 yeni)"), TX("Value changes (old \u2192 new)")))
End Function


' Donem alani: duzendeki alanlardan butun degerleri yil veren ilki
Private Function ArsPeriodField(ByVal kup As String, ByVal lay As String) As String
    Dim f As Variant, i As Long, r As Variant, j As Long, ok As Boolean
    f = Split(lay, ArsFS())
    For i = 0 To UBound(f)
        r = ArsRows("SELECT b.deger FROM arsiv_boyut AS b INNER JOIN arsiv_anahtar AS a ON a.sid = b.sid WHERE a.kup = ? AND a.duzen = ? AND b.alan = ? LIMIT 20", Array(kup, lay, CStr(f(i))))
        If IsArray(r) Then
            ok = True
            For j = 0 To UBound(r, 2)
                If IsNull(ArsYearOf("" & r(0, j))) Then ok = False
            Next j
            If ok Then
                ArsPeriodField = CStr(f(i))
                Exit Function
            End If
        End If
    Next i
End Function


Private Sub ArsFirstParam(ByVal sql As String, ByVal tok As String, ByRef p As Long, ByRef nm As String)
    Dim k As Long
    k = InStr(sql, tok)
    If k > 0 Then
        If p = 0 Or k < p Then
            p = k
            nm = Mid$(tok, 2)
        End If
    End If
End Sub


Public Sub G_ArsAnaliz()
    Dim kup As String, lay As String, alan As String, ws As Object, r As Long, q As Long, sql As String, prm() As Variant, np As Long, p As Long, nm As String, rs As Object, c As Long, data As Variant, i As Long, j As Long
    On Error GoTo Fail
    If Not ArsOpenRead() Then
        If Len(arErr) > 0 Then
            Say T2(TX("Ar\u015Fiv a\u00E7\u0131lamad\u0131: "), "Could not open the archive: ") & arErr
        Else
            Say T2(TX("Ar\u015Fivde hen\u00FCz \u00E7ekim yok."), "The archive has no pulls yet.")
        End If
        Exit Sub
    End If
    If arBk <> "sqlite" Then
        ArsClose
        Say T2(TX("Analiz sorgular\u0131 (CTE ve pencere fonksiyonlar\u0131) SQLite ar\u015Fivinde \u00E7al\u0131\u015F\u0131r. Bu ar\u015Fiv Access'te: SQLite ODBC s\u00FCr\u00FCc\u00FCs\u00FCn\u00FC kurup ar\u015Fivi yeniden ba\u015Flatabilir ya da HTML s\u00FCr\u00FCm\u00FCnde ar\u015Fiv dosyas\u0131n\u0131 a\u00E7abilirsin."), "The analysis queries (CTEs and window functions) need a SQLite archive. This archive is in Access: install the SQLite ODBC driver, or open the archive file in the HTML version.")
        Exit Sub
    End If
    kup = ArsLastCube()
    If Len(kup) = 0 Then
        ArsClose
        Say T2(TX("Ar\u015Fivde hen\u00FCz \u00E7ekim yok."), "The archive has no pulls yet.")
        Exit Sub
    End If
    lay = ArsMainLayout(kup)
    alan = ArsPeriodField(kup, lay)
    Application.ScreenUpdating = False
    Set ws = ArsSheet(Application.ActiveWorkbook, T2(TX("Ar\u015Fiv analizleri"), "Archive analyses"))
    ArsSheetTitle ws, T2(TX("Ar\u015Fiv analizleri: "), "Archive analyses: ") & kup, T2(TX("SQLite sorgular\u0131: CTE (WITH), LAG, SUM OVER, RANK. Sorgu metni her ba\u015Fl\u0131\u011F\u0131n alt\u0131nda."), "SQLite queries: CTE (WITH), LAG, SUM OVER, RANK. The query text is under each title.")
    r = 3
    For q = 1 To 5
        sql = ArsQuerySql(q)
        ' :ad parametreleri sirayla ? olur
        np = 0
        ReDim prm(0 To 8)
        Do
            p = 0
            nm = ""
            ArsFirstParam sql, ":kup", p, nm
            ArsFirstParam sql, ":duzen", p, nm
            ArsFirstParam sql, ":alan", p, nm
            If p = 0 Then Exit Do
            sql = Left$(sql, p - 1) & "?" & Mid$(sql, p + Len(nm) + 1)
            prm(np) = IIf(nm = "kup", kup, IIf(nm = "duzen", lay, alan))
            np = np + 1
        Loop
        r = r + 2
        ws.Cells(r, 1).Value = "'" & ArsQueryName(q)
        ws.Cells(r, 1).Font.Bold = True
        r = r + 1
        ws.Cells(r, 1).Value = "'" & ArsQuerySql(q)
        ws.Cells(r, 1).WrapText = False
        If np > 0 Then
            ReDim Preserve prm(0 To np - 1)
            Set rs = ArsCmd(sql, prm).Execute
        Else
            Set rs = ArsCmd(sql, Empty).Execute
        End If
        r = r + 1
        For c = 0 To rs.Fields.Count - 1
            ws.Cells(r, c + 1).Value = "'" & rs.Fields(c).Name
            ws.Cells(r, c + 1).Font.Bold = True
        Next c
        If Not rs.EOF Then
            data = rs.GetRows(200)
            For j = 0 To UBound(data, 2)
                For i = 0 To UBound(data, 1)
                    If VarType(data(i, j)) = vbString Then
                        ' SQLite ODBC hesaplanan sutunlari metin dondurur: sayi gibi durani sayi yaz
                        If ArsNumLike(Trim$(CStr(data(i, j)))) Then
                            ws.Cells(r + 1 + j, i + 1).Value = Val(Trim$(CStr(data(i, j))))
                        Else
                            ws.Cells(r + 1 + j, i + 1).Value = "'" & data(i, j)
                        End If
                    Else
                        ws.Cells(r + 1 + j, i + 1).Value = data(i, j)
                    End If
                Next i
            Next j
            r = r + 1 + UBound(data, 2)
        End If
        rs.Close
    Next q
    ArsClose
    Application.ScreenUpdating = True
    ArsFitCols ws
    ws.Activate
    Exit Sub
Fail:
    ArsClose
    Application.ScreenUpdating = True
    Oops
End Sub


Public Sub G_ArsKlasor()
    Dim f As String, ans As String, kind As String
    f = ArsFolder()
    If ArsExists(f & "\otopano_arsiv.sqlite") Then
        kind = "SQLite"
    ElseIf ArsExists(f & "\otopano_arsiv.accdb") Then
        kind = "Access"
    Else
        kind = T2(TX("hen\u00FCz yok (ilk \u00E7ekimde kurulur)"), "not created yet (created on the first pull)")
    End If
    If Not AskTextUI(T2(TX("Ar\u015Fiv klas\u00F6r\u00FC. Ar\u015Fiv: "), "Archive folder. Archive: ") & kind & T2(TX(". Yedekler bu klas\u00F6r\u00FCn Yedek alt klas\u00F6r\u00FCnde (son 20). De\u011Fi\u015Ftirmek i\u00E7in yeni klas\u00F6r\u00FC yaz:"), ". Backups are in its Yedek subfolder (last 20). To change it, type a new folder:"), f, ans) Then Exit Sub
    ans = Trim$(ans)
    If Right$(ans, 1) = "\" Then ans = Left$(ans, Len(ans) - 1)
    If Len(ans) = 0 Or ans = f Then Exit Sub
    OzRegSet "ArsivKlasor", ans
    Say T2(TX("Ar\u015Fiv klas\u00F6r\u00FC: "), "Archive folder: ") & ans & T2(TX(". Eski klas\u00F6rdeki ar\u015Fiv ta\u015F\u0131nmad\u0131; istersen dosyay\u0131 kendin ta\u015F\u0131."), ". The archive in the old folder was not moved; move the file yourself if you want.")
End Sub


' Demo: 3 yillik sentetik kup; arsiv ayri bir demo dosyasinda (gercek arsive dokunmaz)
Public Sub G_ArsDemo()
    Dim ws As Object, r As Long, f As String
    On Error GoTo Fail
    f = ArsFolder() & "\Demo"
    If ArsHasAdo() Then
        ArsMkDir f
        On Error Resume Next
        Kill f & "\otopano_arsiv.sqlite"
        Kill f & "\otopano_arsiv.accdb"
        Err.Clear
        On Error GoTo Fail
    End If
    Application.ScreenUpdating = False
    Set ws = ArsSheet(Application.ActiveWorkbook, T2(TX("Ar\u015Fiv demosu"), "Archive demo"))
    ArsSheetTitle ws, T2(TX("K\u00FCp ar\u015Fivi demosu: 3 y\u0131ll\u0131k sentetik k\u00FCp"), "Cube archive demo: 3-year synthetic cube"), T2(TX("Kurgusal sat\u0131\u015F k\u00FCp\u00FC: 2024-2026, 4 b\u00F6lge, 3 \u00FCr\u00FCn grubu. \u015Eirket verisi yok."), "A fictional sales cube: 2024-2026, 4 regions, 3 product groups. No company data.")
    ArsMemReset
    r = 2
    ArsDemoRun ws, r, f
    Application.ScreenUpdating = True
    ArsFitCols ws
    ws.Activate
    Exit Sub
Fail:
    ArsClose
    Application.ScreenUpdating = True
    Oops
End Sub


' Demo adimlari: dosya deposunda her yazan adimdan once kapatilir, yedeklenir, yeniden acilir
Private Sub ArsDemoRun(ByVal ws As Object, ByRef r As Long, ByVal folder As String)
    arDemoDir = folder
    arSkipBk = False
    If Not ArsOpen(folder, True) Then Err.Raise 1004, , arErr
    ArsDemoSteps ws, r
    ArsClose
    If arBk = "mem" And Not ws Is Nothing And Not arMemOk Then
        r = r + 2
        ws.Cells(r, 1).Value = "'" & T2(TX("Bu bilgisayarda SQLite ODBC s\u00FCr\u00FCc\u00FCs\u00FC ya da Access motoru bulunamad\u0131; demo bellekte \u00E7al\u0131\u015Ft\u0131. Ger\u00E7ek ar\u015Fiv i\u00E7in proje dok\u00FCman\u0131ndaki kurulum ad\u0131mlar\u0131na bak."), "No SQLite ODBC driver or Access engine on this computer; the demo ran in memory. See the project document for the setup steps.")
    End If
End Sub


Private Sub ArsDemoReopen(ByVal withBackup As Boolean)
    If arBk = "mem" Then Exit Sub
    ArsClose
    arSkipBk = Not withBackup
    If Not ArsOpen(arDemoDir, True) Then
        arSkipBk = False
        Err.Raise 1004, , arErr
    End If
    arSkipBk = False
End Sub


' Kod ice aktarildiysa tek seferlik kurulum: kendini eklenti olarak kaydeder ve etkinlestirir.
Public Sub Otopano_Kur()
    Dim target As String, a As Object, tmp As String, tmp2 As String, ok As Boolean, stamp As String
    target = Application.UserLibraryPath & "Otopano.xlam"
    If MsgBox(LX(TX("Otopano \u015Fu klas\u00F6re eklenti olarak kurulacak ve Excel'e kendi sekmesi eklenecek:")) & vbCrLf & target, vbOKCancel + vbQuestion, "Otopano") <> vbOK Then Exit Sub
    On Error GoTo Fail
    Application.DisplayAlerts = False
    On Error Resume Next
    ' Eski surum yukluyse once kapatilir (dosya kilitli kalmasin); ad Excel surumune gore "Otopano" ya da "Otopano.xlam"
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
    ' Bazi Excel surumlerinde SaveAs .xlam dosyasini yazar ama acik kitap eski bicimde kalir;
    ' o durumda kopya kitaptan degil, yazilan .xlam dosyasindan alinir (makrolar korunur)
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
        MsgBox LX(TX("Kurulum bitti. \u015Eeritte Otopano sekmesi a\u00E7\u0131ld\u0131. G\u00F6r\u00FCnmezse Excel'i kapat\u0131p a\u00E7.")) & vbCrLf & vbCrLf & LX(TX("Ba\u015Fkas\u0131na vermek i\u00E7in bu dosyay\u0131 payla\u015Fabilirsin:")) & vbCrLf & target, vbInformation, "Otopano"
        ThisWorkbook.Close SaveChanges:=False
    Else
        BuildMenu
        MsgBox LX(TX("Eklenti kuruldu ama sekme eklenemedi. D\u00FC\u011Fmeler Eklentiler sekmesinde, Otopano men\u00FCs\u00FCnde.")), vbExclamation, "Otopano"
    End If
    Exit Sub
Fail:
    Application.DisplayAlerts = True
    stamp = Err.Description & " (" & Err.Number & ")"
    MsgBox LX(TX("Kurulum olmad\u0131: ")) & stamp, vbExclamation, "Otopano"
End Sub

