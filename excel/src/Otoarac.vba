Attribute VB_Name = "Otoarac"
Option Explicit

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
Private mPExp() As Boolean ' sütun 10E4 gibi kodlardan oluşuyor
Private mAnyExp As Boolean
' Karışan etiketler (TamFix): sütun başına etiket sözlüğü, sayıları, hata hücresi var mı; sayım belleği; özet süzgecinde karışma var mı
Private mTamM() As Object
Private mTamA() As Variant
Private mTamE() As Boolean
Private mTamC As Object
Private mTamF(1 To 3) As Boolean
Private mTamN As Long
Private mTamCan As Long ' her hesapta çalışan (süzgece bağlı olmayan) SUMPRODUCT sayısı
Private mTamKal As Long ' ayrılamama nedeni: 1 hata hücresi, 2 çok satır, 4 sonuç denetim toplamını tutmadı, 8 formül uzun, 16 denetlenemedi
Private mTamR() As Variant ' satır -> etiket sırası
Private mTamX() As Variant ' aynı etiketin sonraki satırı
Private mTamV() As Variant ' sütunun değerleri
Private mTamK(1 To 4, 1 To 40) As Double ' son çağrının koşulları: tür, sütun, değer, değer
Private mTamKS As Long
Private mTamSus As Boolean ' etiket sayımı yapılamadı
Private mTamBoz As Boolean ' formül adımı hatayla bitti, sayfa eski hâline döndü
Private mTamErr As String ' ilk hatanın adımı, numarası ve açıklaması (nota yazılır)
Private mTamAdim As String
Private mTamTop As Boolean ' sayılacak etiketler toplanıyor; hepsi tek seferde hücre formülüyle sayılır (TamSayTop)
Private mTamQN As Long
Private mTamQF() As String ' formül
Private mTamQK() As String ' bellek anahtarı
Private mTamQ1() As String ' ölçüt yazısı
Private mTamQ2() As String
Private mTamQC() As Long ' sütun (0: koşul değeri)
Private mTamQB() As Long ' olması gereken sayı
Private mTamEM As Object ' koşul değerleri
Private mTamEV() As Double
Private mTamEN As Long
Private mTamTur As Long
Private mTamHuc As Object ' denetlenen hücre (boşsa denetim yok)
Private mTamYaz As String
Private mTamSoz As String
Private mPBad() As String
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

' Aktif tabloyu okur, her sütunun türünü, toplama biçimini ve değerlerini çıkarır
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
        Say "Tablonun ilk satırında başlıklar olmalı."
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
        Say "Başlığın altında veri yok."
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
    ReDim mPExp(1 To nC)
    mAnyExp = False
    ReDim mTamM(1 To nC)
    ReDim mTamA(1 To nC)
    ReDim mTamE(1 To nC)
    ReDim mTamR(1 To nC)
    ReDim mTamX(1 To nC)
    ReDim mTamV(1 To nC)
    mTamSus = False
    mTamErr = ""
    mTamTop = False
    mTamQN = 0
    Set mTamC = NewSet()
    ReDim mPBad(1 To nC)
    ReDim mPSum(1 To nC)
    ReDim mPUniq(1 To nC)
    ReDim mPOrd(1 To nC)
    ReDim mPVals(1 To nC)
    ReDim mPMin(1 To nC)
    ReDim mPMax(1 To nC)
    GroupVotes data, nR, nC, voteC, voteD
    For c = 1 To nC
        ' Düz tablodaki değer sütunları az çeşitli olsa da (her ay aynı plan) ölçüdür
        ProfileOne t, data, c, nR, voteC, voteD, IIf(dzAt > 0, K_NUM, 0)
        If InStr(t.ws.Name, T2(" (düz)", " (tidy)")) > 0 And mPNames(c) = T2("Dönem", "Period") Then dzAt = c
    Next c
    ProfileActive = True
End Function

' Günün saati olan sütun (başlangıç saati 19:15): toplanmaz, ortalaması alınmaz. Excel "19:15" yazısını düz sayfaya yazınca sayıya
' çevirir; özet "Başlangıç saati (ortalama) 0,56" kartı kuruyordu (gerçek Excel denemesi, 24 Aralık 2026)
Private Function ClockCol(ByRef t As TableCtx, ByVal c As Long, ByVal nR As Long) As Boolean
    Dim r As Long, v As Variant, f As String, n As Long
    For r = 1 To nR
        v = t.ws.Cells(t.firstRow + r - 1, t.firstCol + c - 1).Value2
        If Not IsError(v) Then
            If Not IsEmpty(v) Then
                If VarType(v) = vbString Then Exit Function
                If CDbl(v) < 0 Or CDbl(v) >= 1 Then Exit Function
                If n = 0 Then
                    f = LCase$("" & t.ws.Cells(t.firstRow + r - 1, t.firstCol + c - 1).NumberFormat)
                    If InStr(f, "h") = 0 Or InStr(f, ":") = 0 Or InStr(f, "y") > 0 Or InStr(f, "d") > 0 Then Exit Function
                End If
                n = n + 1
                If n >= 200 Then Exit For
            End If
        End If
    Next r
    ClockCol = (n > 0)
End Function

Private Sub ProfileOne(ByRef t As TableCtx, ByRef data As Variant, ByVal c As Long, ByVal nR As Long, ByVal voteC As Long, ByVal voteD As Long, ByVal fk As Long)
    Dim info As ColInfo, p As Variant, i As Long, s As String
    info.Nm = CStr(t.ws.Cells(t.hdrRow, t.firstCol + c - 1).Text)
    If Len(info.Nm) = 0 Then info.Nm = T2("Sütun ", "Column ") & c
    ConvertColumn data, c, nR, info, voteC, voteD, False, fk
    mPNames(c) = info.Nm
    mPKind(c) = info.Kind
    mPExp(c) = info.Exp
    If info.Exp Then mAnyExp = True
    mPSum(c) = info.AggSum
    mPUniq(c) = info.Uniq
    mPOrd(c) = info.Ordered
    mPMin(c) = info.MinV
    mPMax(c) = info.MaxV
    ' Okunamayan değer ve belirsiz tür Özet'in notlarında sayfa satırıyla yazılır
    mPBad(c) = info.KodNot
    If Len(info.BadAt) > 0 Then
        p = Split(Mid$(info.BadAt, 2), ",")
        For i = 0 To UBound(p)
            s = s & IIf(i > 0, ", ", "") & (t.firstRow + CLng(p(i)) - 1)
        Next i
        mPBad(c) = info.Invalid & T2(" değer sayı olarak okunamadı, boş sayıldı. Satır: ", " values could not be read as numbers and were treated as blank. Row: ") & s & IIf(info.Invalid > 5, ", ...", "") & "."
    End If
    If Left$(info.Nm, 1) = "_" Then mPKind(c) = K_TEXT
    If mPKind(c) = K_NUM Or mPKind(c) = K_DATE Then
        If ClockCol(t, c, nR) Then mPKind(c) = K_CLOCK
    End If
    If mPKind(c) = K_CAT And info.Uniq <= 500 Then mPVals(c) = DistinctJoined(data, c, nR)
End Sub

' Panom sayfasındayken komut çalışırsa panonun kaynak tablosuna döner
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
        Say "Önce veri tablosunda bir hücreye tıkla."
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

' ---------- Yazıdan grafik: Türkçe istek çözümleme ----------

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

' Hata veya boş dönerse spec.Kind boştur. Tek sayı istendiyse Kind = "single".
Private Function ParseChartText(ByVal txt As String, ByRef sp As GSpec) As String
    Dim t3 As String, toks As Variant, n As Long, i As Long, used() As Boolean, t1 As String, t2 As String, agg As String, grain As String, typeW As String, dist As Boolean, trend As Boolean, forceLine As Boolean, forceBar As Boolean, dateC As Long
    Dim c As Long, dimScore() As Long, numScore() As Long, bestN As Long, bestD As Long, mCol As Long, d1 As Long, d2 As Long, s As Long, vals As Variant, j As Long, unknown As String, keyParts As Variant, f As String, stopWords As String, m2 As Long, yMin As Long, yMax As Long
    toks = NameTokens(txt)
    n = UBound(toks)
    If n < 0 Then
        ParseChartText = "Bir şey yazmadın."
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
    ' Tablodaki değerler: Marmara, Ege'de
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
    ' Sütunlar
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
        ParseChartText = "Bu cümleden bir sütun çıkaramadım: " & Trim$(unknown)
        Exit Function
    End If
    ' Karar
    If agg = "count" Then
        sp.Y = ""
    ElseIf mCol > 0 Then
        sp.Y = mPNames(mCol)
    ElseIf BestMeasure() > 0 Then
        sp.Y = mPNames(BestMeasure())
        sp.Note = "Değer belirtmedin, " & sp.Y & " seçildi."
    End If
    If Len(agg) > 0 And agg <> "count" Then
        sp.Agg = agg
    ElseIf Len(sp.Y) > 0 Then
        If mPSum(ProfileIndex(sp.Y)) Then sp.Agg = "sum" Else sp.Agg = "mean"
    Else
        sp.Agg = "count"
    End If
    If Len(Trim$(unknown)) > 0 Then sp.Note = sp.Note & IIf(Len(sp.Note) > 0, " ", "") & "Kullanamadığım kelimeler: " & Trim$(unknown) & "."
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
        Case "sum": AggName = "Toplam"
        Case "mean": AggName = "Ortalama"
        Case "max": AggName = "En yüksek"
        Case "min": AggName = "En düşük"
        Case Else: AggName = "Kayıt sayısı"
    End Select
End Function

Private Function ValueCaption(ByRef sp As GSpec) As String
    If Len(sp.Y) = 0 Or sp.Agg = "count" Then
        ValueCaption = "Kayıt sayısı"
    Else
        ValueCaption = AggName(sp.Agg) & " " & sp.Y
    End If
End Function

Private Function GrainLabel(ByVal g As String) As String
    Select Case g
        Case "day": GrainLabel = "Günlük"
        Case "week": GrainLabel = "Haftalık"
        Case "month": GrainLabel = "Aylık"
        Case "quarter": GrainLabel = "Çeyreklik"
        Case Else: GrainLabel = "Yıllık"
    End Select
End Function

Private Function SpecText(ByRef sp As GSpec) As String
    Dim s As String
    Select Case sp.Kind
        Case "k2"
            s = K2SpecText(sp)
        Case "line"
            s = GrainLabel(sp.Grain) & " " & ValueCaption(sp)
            If Len(sp.X2) > 0 Then s = s & ", " & sp.X2 & " bazında"
        Case "bar"
            s = ValueCaption(sp) & ", " & sp.X & " bazında"
            If sp.Top > 0 Then s = s & ", ilk " & sp.Top
        Case "share"
            s = ValueCaption(sp) & " payı, " & sp.X & " bazında"
        Case "map"
            s = ValueCaption(sp) & ", " & sp.X & " haritası"
        Case "heat"
            s = ValueCaption(sp) & ", " & sp.X & " ve " & sp.X2
        Case "scatter"
            s = sp.X & " ile " & sp.Y & " ilişkisi"
        Case "hist"
            s = sp.X & " dağılımı"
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

' ---------- Üretilebilir grafiklerin tamamı ----------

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

' Önce varsayılan hesaplar, sonra diğerleri: panoda en çok istenen üstte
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
    ' Değer ve hesap ikilileri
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
        Case "line": KindLabel = IIf(sp.AsColumn, "Sütun", "Çizgi")
        Case "bar": KindLabel = "Çubuk"
        Case "share": KindLabel = "Pay"
        Case "map": KindLabel = "Harita"
        Case "heat": KindLabel = "Isı tablosu"
        Case "scatter": KindLabel = "Dağılım"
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

' Grafikle anahtarı eşleştiren gizli sayfa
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
    ' Elle silinen grafiklerin kayıtları temizlenir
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
    ListProgress T2("Grafik listesi 2/4: olası grafikler sayılıyor…", "Chart list 2/4: counting possible charts…")
    n = EnumSpecs(list)
    If n = 0 Then
        Say "Bu tablodan grafik üretilemiyor. Tablonun bir sayı veya kategori sütunu olmalı."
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
            ListProgress T2("Grafik listesi 3/4: ", "Chart list 3/4: ") & Format$(i - 1, "#,##0") & " / " & Format$(n, "#,##0") & T2(" grafik yazıldı", " charts written")
        End If
        arr(i, 1) = SpecText(list(i))
        arr(i, 2) = KindLabel(list(i))
        arr(i, 3) = IIf(list(i).Kind = "scatter" Or list(i).Kind = "hist", list(i).X, IIf(Len(list(i).Y) = 0, "Kayıt sayısı", list(i).Y))
        arr(i, 4) = "|" & IIf(list(i).Kind = "bar" Or list(i).Kind = "share" Or list(i).Kind = "heat" Or list(i).Kind = "map", list(i).X, IIf(list(i).Kind = "k2", ListDimOf(list(i)), "")) & "|" & IIf(K2X2IsDate(list(i)), "", list(i).X2) & "|"
        arr(i, 5) = IIf(Len(list(i).Agg) = 0, "", AggName(list(i).Agg))
        arr(i, 6) = GrainsText(list(i).Grain)
        arr(i, 7) = SpecHay(list(i))
        arr(i, 8) = SpecKey(list(i))
        ' 9: süzgeç sayacı, formülle dolar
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
    ws.Range(ws.Cells(10, 26), ws.Cells(m, 35)).Value = KeepText(arr)
    ws.Cells(9, 34).Value = 0
    all0 = "Tümü"
    ws.Cells(6, 37).Value = "'" & all0
    ' Arama: Türkçe harfler sadeleşir, her kelime aranır
    ws.Cells(1, 37).Formula = "=" & FoldFormula("$C$3")
    For j = 1 To 4
        f = "TRIM(MID(SUBSTITUTE(TRIM($AK$1),"" "",REPT("" "",60))," & ((j - 1) * 60 + 1) & ",60))"
        ws.Cells(1 + j, 38).Formula = "=" & f
        ' Bağlaçlar boş, sık ekler kısaltılmış
        ws.Cells(1 + j, 37).Formula = "=IF(OR($AL$" & (1 + j) & "=""gore"",$AL$" & (1 + j) & "=""ve"",$AL$" & (1 + j) & "=""ile"",$AL$" & (1 + j) & "=""icin"",$AL$" & (1 + j) & "=""bazinda"",$AL$" & (1 + j) & "=""grafik"",$AL$" & (1 + j) & "=""grafigi""),"""",IF(AND(LEN($AL$" & (1 + j) & ")>5,OR(RIGHT($AL$" & (1 + j) & ",4)=""lere"",RIGHT($AL$" & (1 + j) & ",4)=""lara"")),LEFT($AL$" & (1 + j) & ",LEN($AL$" & (1 + j) & ")-4),IF(AND(LEN($AL$" & (1 + j) & ")>4,OR(RIGHT($AL$" & (1 + j) & ",3)=""ler"",RIGHT($AL$" & (1 + j) & ",3)=""lar"")),LEFT($AL$" & (1 + j) & ",LEN($AL$" & (1 + j) & ")-3),IF(AND(LEN($AL$" & (1 + j) & ")>4,OR(RIGHT($AL$" & (1 + j) & ",2)=""de"",RIGHT($AL$" & (1 + j) & ",2)=""da"",RIGHT($AL$" & (1 + j) & ",2)=""ye"",RIGHT($AL$" & (1 + j) & ",2)=""ya"")),LEFT($AL$" & (1 + j) & ",LEN($AL$" & (1 + j) & ")-2),$AL$" & (1 + j) & "))))"
    Next j
    ws.Cells(1, 38).Formula = "=MAX($AH$9:$AH$" & m & ")"
    ws.Range("B3").Value = "Ara"
    ws.Range("B4").Value = "Tür"
    ws.Range("B5").Value = "Değer"
    ws.Range("B6").Value = "Kırılım"
    ws.Range("B7").Value = "Hesap"
    ws.Range("C4:C7").Value = all0
    ' Her süzgecin listesi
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
    ' Sayaç
    ws.Cells(10, 34).Formula = "=AH9+IF(AND(OR($AK$2="""",ISNUMBER(SEARCH($AK$2,AF10))),OR($AK$3="""",ISNUMBER(SEARCH($AK$3,AF10))),OR($AK$4="""",ISNUMBER(SEARCH($AK$4,AF10))),OR($AK$5="""",ISNUMBER(SEARCH($AK$5,AF10))),OR($C$4=$AK$6,AA10=$C$4),OR($C$5=$AK$6,AB10=$C$5),OR($C$6=$AK$6,ISNUMBER(SEARCH(""|""&$C$6&""|"",AC10))),OR($C$7=$AK$6,AD10=$C$7)),1,0)"
    If n > 1 Then ws.Range(ws.Cells(10, 34), ws.Cells(m, 34)).FillDown
    ' Görünen liste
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
    HeaderRowAt ws, 9, 2, Array("No", "Grafik", "Tür", "Değer", "Kırılım", "Hesap", "Zaman", "Durum")
    ws.Range("E3").Formula = "=$AL$1&"" / " & n & " grafik"""
    ListProgress T2("Grafik listesi 4/4: liste hesaplanıyor (", "Chart list 4/4: calculating the list (") & Format$(n, "#,##0") & T2(" grafik)…", " charts)…")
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
    ws.Range("B1").Value = "Grafik listesi"
    ws.Range("B1").Font.Size = 16
    ws.Range("B1").Font.Bold = True
    ws.Range("B2").Value = "Ara kutusuna yaz, Enter'a bas: liste azalır. Satırları seçip düğmeye bas."
    If cut Then ws.Range("B2").Value = "Çok fazla sütun olduğu için ilk 20.000 grafik listelendi. Ara kutusuna yaz, Enter'a bas."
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
    AddActionButton ws, "dugme_ekle", "Seçilenleri panoya ekle", ws.Range("E4").Left, ws.Range("E4").Top, 170, "G_ListeEkle"
    AddActionButton ws, "dugme_cikar", "Seçilenleri panodan çıkar", ws.Range("E6").Left, ws.Range("E6").Top, 170, "G_ListeCikar"
    AddActionButton ws, "dugme_pano", "Panoya git", ws.Range("G4").Left + 20, ws.Range("G4").Top, 90, "G_PanoyaGit"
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

' Yıl ve ay gibi kırılımlar için tablonun sağına gizli sütunlar eklenir.
' Pivot önbelleği kurulmadan önce bir kez yapılır, böylece bütün grafikler aynı önbelleği paylaşır ve dilimleyiciye bağlanır.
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
    ' Yardımcı tablolar 3. satırdan başlar, üst üste binmesin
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
    ' Yeni tür grafikler (ağaç haritası gibi) yalnız Shapes içinde görünebilir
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
    ' Panodaki ısı tabloları da yer kaplar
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

' Üzerine gelince özet gösteren küçük bilgi işareti; grafik noktalarında Excel kendi değerini gösterir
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

' Dağılım ve histogram PivotTable ile yapılamadığı için doğrudan tablodan beslenir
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
        wsH.Cells(3, b0).Value = "'" & sp.X
        wsH.Cells(3, b0 + 1).Value = "Kayıt"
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
        ser.Name = "Kayıt"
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
    ' COUNTIFS ölçütü bölgesel ayraçla okunur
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
        If Not AskTextUI("Nasıl bir grafik istiyorsun?" & vbCrLf & "Örnek: bölge bazında satış, yıllara göre ciro, 2024 aylık adet, Marmara kanal payı", firstTry, txt) Then Exit Sub
        ResetSpec sp
        msg = ParseChartText(txt, sp)
        If Len(msg) > 0 Then
            Say msg & vbCrLf & "Sütunlar: " & ColumnListText()
            firstTry = txt
        ElseIf sp.Kind = "single" Then
            ShowSingle sp
            Exit Sub
        Else
            msg = "Anladığım: " & SpecText(sp) & "."
            If sp.Grain = "year" And sp.Agg = "sum" Then msg = msg & vbCrLf & "Satırlar yıl içinde toplanır."
            If Len(sp.Note) > 0 Then msg = msg & vbCrLf & sp.Note
            If AskYesUI(msg & vbCrLf & vbCrLf & "Evet: Panom sayfasına ekle." & vbCrLf & "Hayır: Yeniden yazayım.") Then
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

' Kırılım istenmediyse sonucu sayı olarak söyler, filtreleri de uygular
Private Function SingleValue(ByRef sp As GSpec) As Double
    Dim r As Long, n As Long, vals() As Double, cY As Long, cW As Long, cD As Long, ok As Boolean, v As Variant, dOrd As String
    ReDim vals(1 To mPLast - mPFirst + 1)
    If Len(sp.Y) > 0 Then cY = mPCol1 + ProfileIndex(sp.Y) - 1
    If Len(sp.WhereCol) > 0 Then cW = mPCol1 + ProfileIndex(sp.WhereCol) - 1
    If Len(sp.Years) > 0 Then cD = mPCol1 + FirstDateCol() - 1
    If cD > 0 Then dOrd = RangeOrder(mPWs.Range(mPWs.Cells(mPFirst, cD), mPWs.Cells(mPLast, cD)))
    For r = mPFirst To mPLast
        ok = True
        If cW > 0 Then ok = ListHas(sp.WhereVals, CStr(mPWs.Cells(r, cW).Value))
        If ok And cD > 0 Then
            v = mPWs.Cells(r, cD).Value
            If VarType(v) = vbString Then v = ParseDateText(CStr(v), dOrd)
            If IsEmpty(v) Then
                ok = False
            Else
                ok = ListHas(sp.Years, CStr(Year(CDbl(v))))
            End If
        End If
        If ok Then
            If cY > 0 Then
                v = NormCell(mPWs.Cells(r, cY).Value)
                If VarType(v) = vbString Then v = ParseNum(v, TextDec(CStr(v)))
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
    Say SpecText(sp) & ": " & Format$(SingleValue(sp), "#,##0.##") & IIf(Len(sp.Note) > 0, vbCrLf & sp.Note, "") & vbCrLf & "Grafik için kırılım ekle: bölge bazında, aylık gibi."
    Exit Sub
Fail:
    Oops
End Sub

Public Sub G_Onerilen()
    Dim wb As Object, calcOld As Long
    If Not ProfileActive() Then Exit Sub
    On Error GoTo Fail
    ' Büyük tabloda ~45 sn sürebiliyor (Excel denemesi, 7 Aralık): hesaplama sona bırakılır, durum çubuğu adım ve sayaç gösterir
    calcOld = ListCalcOff()
    ListProgress T2("Grafik listesi 1/4: yardımcı hesaplar hazırlanıyor…", "Chart list 1/4: preparing helper calculations…")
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

' Durum çubuğu iletisi; Excel'in donmuş görünmemesi için olay kuyruğuna da sıra verir
Private Sub ListProgress(ByVal msg As String)
    On Error Resume Next
    Application.StatusBar = "Otopano · " & msg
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
        Say "Listeden en az bir satır seç."
        Exit Sub
    End If
    keys = Split(sKeys, vbLf)
    n = UBound(keys)
    If n > 12 Then
        If Not AskYesUI(n & " grafik eklenecek. Devam edilsin mi?") Then Exit Sub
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
    Say added & " grafik Panom sayfasına eklendi."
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
        Say "Listeden en az bir satır seç."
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
        Say "Panom sayfası henüz yok. Listeden grafik ekle."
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

' ---------- Etkileşimler: nerede ne olacağı ----------

' Soru cevabı: numara, geçersizse varsayılan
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
    If AskTextUI("Bu panoda tooltip nerede olsun?" & vbCrLf & "1 = Tüm grafiklerde, ayrıntılı (i işareti)" & vbCrLf & "2 = Yalnız Excel'in değer ipucu" & vbCrLf & "3 = Grafik grafik seçeceğim", "1", a) Then tipN = AnswerNo(a, 3, 1)
    a = "1"
    If AskTextUI("Drillthrough nerede olsun?" & vbCrLf & "1 = Tüm grafiklerde" & vbCrLf & "2 = Hiçbirinde" & vbCrLf & "3 = Grafik grafik seçeceğim", "1", a) Then drillN = AnswerNo(a, 3, 1)
    a = "1"
    If AskTextUI("Yer imleri nerede olsun?" & vbCrLf & "1 = Panonun üstünde düğme olarak" & vbCrLf & "2 = Yalnız menüde", "1", a) Then bmN = AnswerNo(a, 2, 1)
    If tipN = 3 Or drillN = 3 Then Say "Grafikleri ekledikten sonra menüdeki Etkileşimler komutuyla grafik grafik seçebilirsin."
    Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    ws.Name = "Panom_Ayar"
    SetupAyar ws, IIf(tipN = 2, "Basit", "Ayrıntılı"), IIf(drillN = 2, "Hayır", "Evet"), IIf(bmN = 2, "Hayır", "Evet")
    ws.Visible = -1
End Sub

Private Sub SetupAyar(ByVal ws As Object, ByVal tipDef As String, ByVal drillDef As String, ByVal bmDef As String)
    ws.Range("B1").Value = "Etkileşimler"
    ws.Range("B3").Value = "Yeni grafikte tooltip"
    ws.Range("C3").Value = tipDef
    ws.Range("B4").Value = "Yeni grafikte drillthrough"
    ws.Range("C4").Value = drillDef
    ws.Range("B5").Value = "Yer imi düğmeleri panoda"
    ws.Range("C5").Value = bmDef
    ws.Range("B6").Value = "Excel fare ipucu (bütün Excel)"
    ws.Range("C6").Value = "Açık"
    HeaderRowAt ws, 9, 2, Array("Grafik", "Tooltip", "Drillthrough", "Yer imi", "Panoda")
    On Error Resume Next
    ws.Range("B1").Font.Size = 16
    ws.Range("B1").Font.Bold = True
    ws.Range("B2").Value = "Hücreleri değiştir, Uygula düğmesine bas. Değişiklik mevcut panoya işlenir."
    ws.Columns(1).ColumnWidth = 1.5
    ws.Columns(2).ColumnWidth = 52
    ws.Columns(3).ColumnWidth = 12
    ws.Columns(4).ColumnWidth = 12
    ws.Columns(5).ColumnWidth = 10
    ws.Columns(6).ColumnWidth = 10
    ws.Columns(8).Hidden = True
    ws.Range("K1").Value = "Ayrıntılı"
    ws.Range("K2").Value = "Basit"
    ws.Range("L1").Value = "Evet"
    ws.Range("L2").Value = "Hayır"
    ws.Range("M1").Value = "Açık"
    ws.Range("M2").Value = "Kapalı"
    ws.Range("K:M").EntireColumn.Hidden = True
    ws.Range("C3").Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$K$1:$K$2"
    ws.Range("C4:C5").Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$L$1:$L$2"
    ws.Range("C6").Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$M$1:$M$2"
    ws.Range("C3:C6").Interior.Color = RGB(255, 249, 219)
    AddActionButton ws, "dugme_uygula", "Uygula", ws.Range("E3").Left, ws.Range("E3").Top, 90, "G_AyarUygula"
    AddActionButton ws, "dugme_pano", "Panoya git", ws.Range("E5").Left, ws.Range("E5").Top, 90, "G_PanoyaGit"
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
    ws.Cells(r, 3).Value = IIf(hasPt, ws.Range("C3").Value, "Basit")
    ws.Cells(r, 4).Value = IIf(hasPt, ws.Range("C4").Value, "Hayır")
    ws.Cells(r, 5).Value = "Evet"
    ws.Cells(r, 6).Value = IIf(co.Visible, "Evet", "Hayır")
    On Error Resume Next
    ws.Cells(r, 3).Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$K$1:$K$2"
    ws.Range(ws.Cells(r, 4), ws.Cells(r, 6)).Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$L$1:$L$2"
    ws.Range(ws.Cells(r, 3), ws.Cells(r, 6)).Interior.Color = RGB(255, 249, 219)
    On Error GoTo 0
End Sub

' Yeni grafik varsayılanları hemen uygulanır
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
    If tipMode = "Ayrıntılı" Then AddInfoTip wsP, pt, co.Left + co.Width - 24, co.Top + 5, ChartTitleOf(co)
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
        Say "Önce panoya grafik ekle."
        Exit Sub
    End If
    Set ws = FindInBook(wsP, "Panom_Ayar")
    If ws Is Nothing Then
        AskIxDefaults wb
        Set ws = FindInBook(wsP, "Panom_Ayar")
    End If
    ws.Range("H1").Value = "'" & wsP.Name
    ' Silinen grafiklerin satırı kalkar, yenileri eklenir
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
    Application.ShowChartTipNames = (CStr(ws.Range("C6").Value) = "Açık")
    Application.ShowChartTipValues = (CStr(ws.Range("C6").Value) = "Açık")
    On Error GoTo Fail
    RefreshBmButtons wsP
    Application.ScreenUpdating = True
    wsP.Activate
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub

' Yer imine dahil değilse görünümü değiştirilmez
Private Function ChartInBookmark(ByVal wb As Object, ByVal chartName As String) As Boolean
    Dim ws As Object, r As Long
    ChartInBookmark = True
    Set ws = FindInBook(wb.Worksheets(1), "Panom_Ayar")
    If ws Is Nothing Then Exit Function
    r = AyarRowOf(ws, chartName)
    If r > 0 Then ChartInBookmark = (CStr(ws.Cells(r, 5).Value) <> "Hayır")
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
    If Not a Is Nothing Then show = (CStr(a.Range("C5").Value) <> "Hayır")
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
        Say "Kayıtlı görünüm yok."
        Exit Sub
    End If
    names = Split(BookmarkNames(ws), vbLf)
    For i = 0 To UBound(names)
        If Len(names(i)) > 0 Then s = s & (i + 1) & " = " & names(i) & vbCrLf
    Next i
    If Len(s) = 0 Then Exit Sub
    If Not AskTextUI("Hangi görünüm silinsin?" & vbCrLf & vbCrLf & s, "", ans) Then Exit Sub
    If Not IsDigitsOnly(ans) Or Len(ans) = 0 Then Exit Sub
    k = CLng(ans) - 1
    If k < 0 Or k > UBound(names) Then Exit Sub
    DeleteBookmarkRows ws, CStr(names(k))
    Set wsP = ActiveBoard(wb)
    If Not wsP Is Nothing Then RefreshBmButtons wsP
End Sub

' ---------- Drillthrough: PivotTable'ın kendi detay özelliği ----------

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
        s = s & n & " = Isı tablosu: " & Left$(CStr(wsP.PivotTables(i).TableRange1.Cells(1, 1).Offset(-1, 0).Text), 40) & vbCrLf
    Next i
    If n = 0 Then
        Say "Panoda detayı açılabilen grafik yok. Dağılım ve histogram grafikleri PivotTable kullanmadığı için detay açmaz."
        Exit Function
    End If
    If n = 1 Then
        Set ChoosePivot = PivotFromPick(wsP, names(1))
        Exit Function
    End If
    If Not AskTextUI("Hangi grafiğin detayı?" & vbCrLf & vbCrLf & s, "1", ans) Then Exit Function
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
        If Not AskTextUI("Hangi değerin detayı?" & vbCrLf & vbCrLf & s, "1", ans) Then Exit Sub
        If Not IsDigitsOnly(ans) Or Len(ans) = 0 Then Exit Sub
        r = CLng(ans)
        If r < 1 Or r > nR Then Exit Sub
    End If
    If nC > 1 Then
        s = ""
        For i = 1 To nC
            If i <= 40 Then s = s & i & " = " & Left$(CStr(body.Cells(1, i).Offset(-1, 0).Text), 24) & vbCrLf
        Next i
        If Not AskTextUI("Hangi kırılım?" & vbCrLf & vbCrLf & s, "1", ans) Then Exit Sub
        If Not IsDigitsOnly(ans) Or Len(ans) = 0 Then Exit Sub
        c = CLng(ans)
        If c < 1 Or c > nC Then Exit Sub
    End If
    lbl = CStr(body.Cells(r, 1).Offset(0, -1).Text)
    If nC > 1 Then lbl = lbl & " " & CStr(body.Cells(1, c).Offset(-1, 0).Text)
    body.Cells(r, c).ShowDetail = True
    Set wsD = Application.ActiveSheet
    ' Yardımcı sütunlar çıkarılır
    For i = wsD.UsedRange.Columns.Count To 1 Step -1
        If Left$(CStr(wsD.UsedRange.Cells(1, i).Value), 1) = "_" Then wsD.UsedRange.Columns(i).Delete
    Next i
    nm = Left$("Detay " & CleanSheetName(lbl), 28)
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
        Say "Önce panoya grafik ekle."
        Exit Sub
    End If
    Set pt = ChoosePivot(wsP)
    If pt Is Nothing Then Exit Sub
    DrillInto pt
    Exit Sub
Fail:
    Oops
End Sub

' Dilimleyici: panodaki tüm PivotTable'lara bağlanır
Public Sub G_Dilimleyici()
    Dim s As String, c As Long, ans As String, k As Long, wb As Object, wsP As Object, wsH As Object, pt As Object, sc As Object, firstPt As Object, field As String, nSl As Long, i As Long, topY As Double
    If Not ProfileActive() Then Exit Sub
    For c = 1 To mPN
        If mPKind(c) = K_CAT Or mPKind(c) = K_DATE Then s = s & c & " = " & mPNames(c) & vbCrLf
    Next c
    If Not AskTextUI("Hangi sütunlar için dilimleyici kurulsun? (örnek: 2,3)" & vbCrLf & vbCrLf & s, "", ans) Then Exit Sub
    Set wb = mPWs.Parent
    Set wsP = FindInBook(wb.Worksheets(1), "Panom")
    Set wsH = FindInBook(wb.Worksheets(1), "Panom_Hesap")
    If wsP Is Nothing Or wsH Is Nothing Then
        Say "Önce Panom sayfasına bir grafik ekle."
        Exit Sub
    End If
    On Error Resume Next
    Set firstPt = wsH.PivotTables(1)
    On Error GoTo 0
    If firstPt Is Nothing Then
        Say "Panoda PivotTable grafiği yok."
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
        Say "Tabloda sayı sütunu yok."
        Exit Sub
    End If
    If Not AskTextUI("KPI kartı için sütun numaraları (örnek: 3,4)" & vbCrLf & vbCrLf & s, "", ans) Then Exit Sub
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
    ' Bilgi işaretleri yeniden hesaplanır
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

' Tabloya eklenen satırları panoya alır: yardımcı sütunlar uzar, pivot kaynağı güncellenir, ham grafikler yeniden çizilir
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
    ' Dağılım, histogram ve harita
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
    If Not done And wsH.PivotTables.Count + wsP.PivotTables.Count > 0 Then ExtendPanoSource = "Pivot kaynağı otomatik güncellenemedi. Yeni satırlar için grafikleri yeniden ekle."
End Function

' ---------- Türkiye haritası ----------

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
        Say "Panom sayfası yok."
        Exit Sub
    End If
    If wsP.ChartObjects.Count = 0 Then
        Say "Panoda grafik yok."
        Exit Sub
    End If
    For i = 1 To wsP.ChartObjects.Count
        Set co = wsP.ChartObjects(i)
        s = s & i & IIf(co.Visible, " [açık] ", " [gizli] ") & Left$(ChartTitleOf(co), 46) & vbCrLf
    Next i
    If Not AskTextUI("Gizlemek veya geri açmak istediklerinin numarasını yaz (örnek: 2,4). Kalıcı silmek için grafiği seçip Delete'e bas." & vbCrLf & vbCrLf & s, "", ans) Then Exit Sub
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

' ---------- Yer imleri: dilimleyici seçimi ve görünen grafikler ----------

Public Sub G_YerImiKaydet()
    Dim wb As Object, ws As Object, nm As String, r As Long, sc As Object, it As Object, co As Object, wsP As Object, sel As String
    Set wb = Application.ActiveWorkbook
    Set wsP = ActiveBoard(wb)
    If wsP Is Nothing Then
        Say "Önce Panom sayfasına grafik ekle."
        Exit Sub
    End If
    If Not AskTextUI("Bu görünümün adı?", "Görünüm 1", nm) Then Exit Sub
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
    Say nm & " kaydedildi."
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
        Say "Kayıtlı görünüm yok."
        Exit Sub
    End If
    names = Split(BookmarkNames(ws), vbLf)
    For i = 0 To UBound(names)
        If Len(names(i)) > 0 Then s = s & (i + 1) & " = " & names(i) & vbCrLf
    Next i
    If Len(s) = 0 Then
        Say "Kayıtlı görünüm yok."
        Exit Sub
    End If
    If Not AskTextUI("Hangi görünüm açılsın?" & vbCrLf & vbCrLf & s, "1", ans) Then Exit Sub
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

' ---------- Tablolar arası ilişki ----------

Public Function NormKey(ByVal v As Variant) As String
    If IsError(v) Or IsEmpty(v) Then Exit Function
    NormKey = LowerTrText(CleanInvisible(CStr(v)))
End Function

' İki sütunun değerleri ne kadar örtüşüyor: anahtar tablosunun kaçı listede var, liste tekil mi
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
                                        tag(n) = Left$(mPNames(c), 16) & " -> " & Left$(w.Name, 14) & "." & Left$(hdr, 14) & " (" & pctTxt & IIf(uq, ", tekil", ", tekrarlı") & ")"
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
        Say "Bu tabloyla diğer sayfalar arasında ilişki bulunamadı. Listeler aynı dosyada ayrı sayfalarda olmalı."
        Exit Sub
    End If
    ' Önce en güvenilir ilişkiler: liste tekil, adlar aynı, örtüşme yüksek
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
    If Not AskTextUI("Bulunan ilişkiler. Yüzde, bu tablodaki değerlerin kaçının listede bulunduğudur." & vbCrLf & vbCrLf & lines & vbCrLf & "Kullanılacak numara:", "1", ans) Then Exit Sub
    If Not IsDigitsOnly(ans) Then Exit Sub
    k = CLng(ans)
    If k < 1 Or k > n Then Exit Sub
    Set w = toWs(k)
    keys = ColumnArray(home.Range(home.Cells(mPFirst, fromCol(k)), home.Cells(mPLast, fromCol(k))))
    Set region = w.UsedRange
    list = ColumnArray(w.Range(w.Cells(region.Row + 1, toCol(k)), w.Cells(region.Row + region.Rows.Count - 1, toCol(k))))
    OverlapStats keys, list, pct, uq, nK
    If Not uq Then
        If Not AskYesUI("Dikkat: Listede aynı değer birden çok kez geçiyor. İlk eşleşen satır getirilir, sonuçlar yanıltıcı olabilir. Devam edilsin mi?") Then Exit Sub
    End If
    ' Getirilecek sütunlar
    s = ""
    For oc = region.Column To region.Column + region.Columns.Count - 1
        If oc <> toCol(k) Then s = s & oc & " = " & CStr(w.Cells(region.Row, oc).Text) & vbCrLf
    Next oc
    If Not AskTextUI("Bu tabloya hangi sütunlar gelsin? (örnek: 2,3)" & vbCrLf & vbCrLf & s, "", names) Then Exit Sub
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
                    errs = NewColumn(t, CStr(w.Cells(region.Row, kc).Text), f, LookupFmt(w, kc, rr1, rr2), target)
                    If errs > missed Then missed = errs
                    added = added + 1
                    home.Cells(mPFirst, fromCol(k)).Select
                End If
            End If
        End If
    Next i
    mOutMode = keep
    If missed > 0 Then
        Say added & " sütun getirildi. " & missed & " satır eşleşmedi. Nedenini görmek için anahtar sütunda DÜŞEYARA ile eşleşme kontrolünü kullan."
    Else
        Say added & " sütun getirildi, bütün satırlar eşleşti."
    End If
    Exit Sub
Fail:
    Oops
End Sub

' ---------- Değer dönüşümleri (Excel'e dokunmaz) ----------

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

' Türkiye biçiminde telefon: 05xx, +90 5xx; rakamları sadeleştirir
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

' Bozuk kodlanmış Türkçe harfler: Ä± -> ı gibi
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

' Yalnız iki baytlık kalıplar (UTF-8 baytları cp1252/latin1 diye okunmuş); tarayıcıdaki fixMojibakePairs ile aynı tablo.
' Tek harflik cp1254 kalıpları (ý, þ) başka dillerde gerçek harf olabileceği için okurken kendiliğinden uygulanmaz.
Public Function FixMojibakePairs(ByVal s As String) As String
    Dim r As String, pairs As Variant, i As Long
    r = s
    If InStr(r, ChrW$(196)) = 0 And InStr(r, ChrW$(197)) = 0 And InStr(r, ChrW$(195)) = 0 Then
        FixMojibakePairs = r
        Exit Function
    End If
    ' İkinci bayt hem cp1252 hem latin1 olarak okunmuş olabilir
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
    ones = Array("", "bir", "iki", "üç", "dört", "beş", "altı", "yedi", "sekiz", "dokuz")
    tens = Array("", "on", "yirmi", "otuz", "kırk", "elli", "altmış", "yetmiş", "seksen", "doksan")
    If n >= 100 Then
        If n \ 100 > 1 Then s = ones(n \ 100) & " "
        s = s & "yüz "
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
    If whole = 0 Then s = "sıfır "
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
    If frac > 0 Then s = s & "virgül " & ThreeDigitsTr(frac)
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

' Aralık kuralı: 90:A;70:B;0:C -> iç içe EĞER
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

' ---------- Sütundan değer üreten araçlar ----------

Private Sub ValueTool(ByVal fn As String, ByVal headerFmt As String, ByVal a1 As String, ByVal a2 As String)
    Dim t As TableCtx, col As Long, v As Variant, r As Long, top As Long, whole As Object, target As Object, h As String, cellH As Object, s As String, n As Long, one(1 To 1, 1 To 1) As Variant
    On Error GoTo Fail
    ' Excel 365: kendiliğinden güncellenen REGEX formülü; eski Excel: değer olarak
    ' OTO.SAYI Türkçe yazımı okur (virgül ondalık); İngilizcede "1,234.50" değer olarak ayıklanır
    If UseModern("rgx") And Not (fn = "number" And OtoEN()) Then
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
    If fn = "dateFix" Then a1 = RangeOrder(whole)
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
        cellH.Value = "'" & UniqueHeader(t, h)
        On Error Resume Next
        cellH.Font.Bold = t.ws.Cells(t.hdrRow, t.lastCol).Font.Bold
        On Error GoTo Fail
    End If
    Set target = t.outWs.Range(t.outWs.Cells(t.firstRow, t.destCol), t.outWs.Cells(t.lastRow, t.destCol))
    If fn = "pad" Then target.NumberFormat = "@"
    If fn = "dateFix" Then target.NumberFormat = OtoDF()
    ' Telefon 0532..., 012 gibi metin sonuç metin kalır; sayı ve tarih sonuç kendi türünde yazılır
    target.Value = KeepText(v)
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
    ' Yazıyla ilgili işlemler sayı ve tarih hücresine dokunmaz
    If VarType(v) <> vbString And (fn = "upperTr" Or fn = "lowerTr" Or fn = "properTr" Or fn = "mojibake") Then
        ApplyValueFn = v
        Exit Function
    End If
    Select Case fn
        Case "email": ApplyValueFn = ExtractEmail(s)
        Case "phone": ApplyValueFn = ExtractPhone(s)
        Case "url": ApplyValueFn = ExtractUrl(s)
        Case "number"
            s = ExtractNumber(s)
            If Len(s) > 0 Then
                p = ParseNum(s, TextDec(s))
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
                ApplyValueFn = ParseDateText(s, a1)
                If IsEmpty(ApplyValueFn) Then ApplyValueFn = v
            End If
        Case Else
            ApplyValueFn = v
    End Select
End Function

Public Sub F_Eposta()
    ValueTool "email", "{h} e-posta", "", ""
End Sub
Public Sub F_Telefon()
    ValueTool "phone", "{h} telefon", "", ""
End Sub
Public Sub F_Link()
    ValueTool "url", "{h} link", "", ""
End Sub
Public Sub F_SayiAyikla()
    ValueTool "number", "{h} sayı", "", ""
End Sub
Public Sub F_Maske()
    ValueTool "mask", "{h} (maskeli)", "", ""
End Sub
Public Sub F_TurkceOnar()
    ValueTool "mojibake", "{h} (onarılmış)", "", ""
End Sub
Public Sub F_BuyukTr()
    ValueTool "upperTr", "{h} (BÜYÜK)", "", ""
End Sub
Public Sub F_KucukTr()
    ValueTool "lowerTr", "{h} (küçük)", "", ""
End Sub
Public Sub F_DuzgunTr()
    ValueTool "properTr", "{h} (düzgün)", "", ""
End Sub
Public Sub F_TarihOnar()
    ValueTool "dateFix", "{h} (tarih)", "", ""
End Sub
Public Sub F_Arasi()
    Dim a As String, b As String
    If Not AskText("Başlangıç işareti?", "(", a) Then Exit Sub
    If Not AskText("Bitiş işareti?", ")", b) Then Exit Sub
    ValueTool "between", "{h} arası", a, b
End Sub
Public Sub F_SifirTamamla()
    Dim n As String
    If Not AskText("Toplam kaç karakter olsun?", "5", n) Then Exit Sub
    If Not IsDigitsOnly(n) Then Exit Sub
    ValueTool "pad", "{h} (sıfırlı)", n, ""
End Sub
Public Sub F_SayiYazi()
    Dim u As String
    If Not AskText("Sonuna ne eklensin? (örnek: TL)", "TL", u) Then Exit Sub
    ValueTool "words", "{h} (yazıyla)", u, ""
End Sub

' ---------- Ek formüller ----------

Public Sub F_YerineKoy()
    Dim a As String, b As String
    If Not AskText("Değiştirilecek metin?", "", a) Then Exit Sub
    If Not AskText("Yerine ne yazılsın?", "", b) Then Exit Sub
    ColumnFormula "SUBSTITUTE({x}," & QuoteText(a) & "," & QuoteText(b) & ")", "{h} (değişmiş)", ""
End Sub
Public Sub F_Temizle()
    ColumnFormula "TRIM(CLEAN({x}))", "{h} (temiz)", ""
End Sub
Public Sub F_Mutlak()
    ColumnFormula "ABS({x})", "{h} mutlak", ""
End Sub
Public Sub F_Tamsayi()
    ColumnFormula "INT({x})", "{h} tam", "0"
End Sub
Public Sub F_YukariYuvarla()
    ColumnWithNumber "ROUNDUP({x},{n})", "Virgülden sonra basamak?", "0", "{h} (yukarı)"
End Sub
Public Sub F_AsagiYuvarla()
    ColumnWithNumber "ROUNDDOWN({x},{n})", "Virgülden sonra basamak?", "0", "{h} (aşağı)"
End Sub
Public Sub F_Mod()
    ColumnWithNumber "MOD({x},{n})", "Kaça bölünsün?", "2", "{h} kalan"
End Sub
Public Sub F_Ceyrek()
    ColumnFormula "ROUNDUP(MONTH({x})/3,0)", "{h} çeyrek", "0"
End Sub
Public Sub F_Hafta()
    ColumnFormula "WEEKNUM({x},21)", "{h} hafta", "0"
End Sub
Public Sub F_HaftaGunu()
    ColumnFormula "WEEKDAY({x},2)", "{h} haftanın günü", "0"
End Sub
Public Sub F_AySonu()
    ColumnFormula "EOMONTH({x},0)", "{h} ay sonu", OtoDF()
End Sub
Public Sub F_AyEkle()
    ColumnWithNumber "EDATE({x},{n})", "Kaç ay eklensin?", "1", "{h} +{n} ay"
End Sub
Public Sub F_YinelenenSay()
    ColumnFormula "COUNTIF({col},{x})", "{h} tekrar sayısı", "0"
End Sub
Public Sub F_ArtiYuzde()
    Dim n As String, lit0 As String
    If Not AskText("Yüzde kaç eklensin? Düşmek için eksi yaz.", "20", n) Then Exit Sub
    lit0 = NumberLiteral(n)
    If Len(lit0) = 0 Then Exit Sub
    ColumnFormula "{x}*(1+" & lit0 & "/100)", "{h} %" & n, ""
End Sub
Public Sub F_Aralik()
    Dim rule As String, f As String, t As TableCtx, target As Object, col As Long, h As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    If Not AskText("Aralık kuralı. Büyükten küçüğe yaz, sınır:sonuç biçiminde:" & vbCrLf & "90:A;70:B;0:C", "90:A;70:B;0:C", rule) Then Exit Sub
    f = BandsFormula(RowRef(t, col), rule)
    If Len(f) = 0 Then
        Say "Kural anlaşılamadı. Örnek: 90:A;70:B;0:C"
        Exit Sub
    End If
    h = HeaderOf(t, col) & " aralığı"
    Finish NewColumn(t, h, f, "", target), h
    Exit Sub
Fail:
    Oops
End Sub
Public Sub F_IsGunu()
    Dim t As TableCtx, c1 As Long, c2 As Long, target As Object
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c1 = Application.ActiveCell.Column
    If Not PickSameSheet(t, HeaderOf(t, c1) & " başlangıç kabul edildi. Bitiş tarihi sütunundan bir hücre seç.", c2) Then Exit Sub
    Finish NewColumn(t, "İş günü", "=NETWORKDAYS(" & RowRef(t, c1) & "," & RowRef(t, c2) & ")", "0", target), "İş günü"
    Exit Sub
Fail:
    Oops
End Sub
Public Sub F_EsitMi()
    Dim t As TableCtx, c1 As Long, c2 As Long, target As Object, h As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c1 = Application.ActiveCell.Column
    If Not PickSameSheet(t, "Karşılaştırılacak sütundan bir hücre seç.", c2) Then Exit Sub
    h = "Aynı mı?"
    Finish NewColumn(t, h, "=IF(EXACT(" & RowRef(t, c1) & "," & RowRef(t, c2) & "),""Aynı"",""Farklı"")", "", target), h
    Exit Sub
Fail:
    Oops
End Sub
Public Sub F_Caprazara()
    ' 365 ve 2021'de ÇAPRAZARA, eski sürümde aynı işi yapan İNDİS+KAÇINCI
    Dim t As TableCtx, keyCol As Long, cKey As Object, cRet As Object, fb As String, whole As Boolean, r1 As Long, r2 As Long, ws As Object, f As String, h As String, target As Object, keyR As String, retR As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    keyCol = Application.ActiveCell.Column
    Set cKey = PickCell(HeaderOf(t, keyCol) & " aranacak. Eşleşen sütundan bir hücre seç. Başka sayfa da olabilir.")
    If cKey Is Nothing Then Exit Sub
    Set cRet = PickCell("Getirilecek sütundan bir hücre seç.")
    If cRet Is Nothing Then Exit Sub
    If Not AskText("Bulunamazsa ne yazsın?", "", fb) Then Exit Sub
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
    If Len(h) = 0 Then h = "Sonuç"
    Finish NewColumn(t, h, f, LookupFmt(ws, cRet.Column, r1, r2), target), h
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
    SummaryRow "MEDIAN", "Medyan"
End Sub
Public Sub F_StdSapma()
    SummaryRow "STDEV", "Standart sapma"
End Sub
Public Sub F_AltToplam()
    ' Süzgeçle gizlenen satırları saymayan toplam
    SummaryRowSub
End Sub
Private Sub SummaryRowSub()
    Dim t As TableCtx, c As Long, rowN As Long, L As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c = Application.ActiveCell.Column
    rowN = t.lastRow + 1
    If Len(CStr(t.ws.Cells(rowN, c).Formula)) > 0 Then
        Say "Tablonun hemen altındaki hücre dolu."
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

' ---------- Seçim üzerinde çalışan araçlar ----------

Private Function WorkRange() As Object
    ' Seçim tek hücreyse aktif tablo, değilse seçim
    If TypeName(Application.Selection) <> "Range" Then Exit Function
    If Application.Selection.Cells.Count = 1 Then
        Set WorkRange = Application.ActiveCell.CurrentRegion
    Else
        Set WorkRange = Application.Intersect(Application.Selection, Application.ActiveSheet.UsedRange)
    End If
End Function

Private Sub InPlace(ByVal fn As String)
    Dim rng As Object, c As Object, n As Long, nv As Variant, k As Long
    Dim sepC(1 To 16384) As String, kodC(1 To 16384) As Boolean
    On Error GoTo Fail
    Set rng = WorkRange()
    If rng Is Nothing Then Exit Sub
    SaveUndo rng
    Application.ScreenUpdating = False
    For Each c In rng.Cells
        ' Ondalık ayraç ve gün/ay sırası hücre hücre değil, sütunun bütününden anlaşılır
        If (fn = "tonum" Or fn = "todate") And VarType(c.Value) = vbString Then
            k = c.Column
            If Len(sepC(k)) = 0 Then
                If fn = "tonum" Then kodC(k) = RangeExp(Application.Intersect(rng, c.EntireColumn))
                If fn = "tonum" Then sepC(k) = RangeDec(Application.Intersect(rng, c.EntireColumn)) Else sepC(k) = RangeOrder(Application.Intersect(rng, c.EntireColumn))
            End If
        End If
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
                            nv = ParseNum(CStr(c.Value), sepC(k))
                            If kodC(k) Then nv = Empty ' 10E4, 1E5: kod, sayıya dönünce birleşir
                            If Not IsEmpty(nv) Then
                                c.NumberFormat = "General"
                                c.Value = nv
                                n = n + 1
                            End If
                        End If
                    End If
                Case "todate"
                    If VarType(c.Value) = vbString Then
                        nv = ParseDateText(CStr(c.Value), sepC(k))
                        If Not IsEmpty(nv) Then
                            c.NumberFormat = OtoDF()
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
    Say n & " hücre değişti. Ctrl+Z ile geri alabilirsin."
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
Public Sub X_TariheYerinde()
    InPlace "todate"
End Sub
Public Sub X_TurkceYerinde()
    InPlace "mojibake"
End Sub
Public Sub X_Madde()
    InPlace "bullet"
End Sub

Public Sub X_AsagiDoldur()
    ' Birleştirilmiş hücreler çözülür, boşluklar üstteki değerle dolar
    Dim rng As Object, c As Object, col As Long, r As Long, area As Object, n As Long, ws As Object, first As Long, last As Long
    On Error GoTo Fail
    Set rng = WorkRange()
    If rng Is Nothing Then Exit Sub
    ' Tek hücre seçiliyse yalnız o sütun doldurulur, tablonun başka boşluklarına dokunulmaz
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
                ws.Cells(r, col).Value = KeepText(ws.Cells(r - 1, col).Value)
                n = n + 1
            End If
        Next r
    Next col
    Application.ScreenUpdating = True
    Say n & " boş hücre üstteki değerle doldu."
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub

Public Sub X_BosSatirSil()
    DeleteBlanks True
End Sub
Public Sub X_BosSutunSil()
    DeleteBlanks False
End Sub
Private Sub DeleteBlanks(ByVal rows As Boolean)
    Dim rng As Object, i As Long, n As Long, ws As Object
    On Error GoTo Fail
    Set rng = Application.ActiveSheet.UsedRange
    Set ws = rng.Worksheet
    If Not AskYesUI(IIf(rows, "Tamamen boş satırlar", "Tamamen boş sütunlar") & " silinsin mi? Bu işlem Ctrl+Z ile geri alınamaz.") Then Exit Sub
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
    Say n & " boş " & IIf(rows, "satır", "sütun") & " silindi."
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
        If Len(ns) = 0 Then ns = T2("Sütun ", "Column ") & (c - t.firstCol + 1)
        ns = ProperTrText(ns)
        If ns <> s Then
            t.ws.Cells(t.hdrRow, c).Value = "'" & ns
            n = n + 1
        End If
    Next c
    Say n & " başlık düzeltildi."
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
    ' Koşullu biçim formülü Excel diline göre değiştiği için doğrudan boyanır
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

' ---------- Karşılaştırma ve özet: yeni sayfaya ----------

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

Public Sub X_BenzersizListe()
    Dim t As TableCtx, col As Long, v As Variant, r As Long, seen As Object, ws As Object, n As Long, k As String, cnt() As Long, vals() As Variant, idx As Long, keep As String
    On Error GoTo Fail
    keep = mOutMode
    mOutMode = "right"
    If Not GetTable(t) Then
        mOutMode = keep
        Exit Sub
    End If
    mOutMode = keep
    col = Application.ActiveCell.Column
    v = ActiveColumnValues(t, col)
    ReDim cnt(1 To UBound(v, 1))
    ReDim vals(1 To UBound(v, 1))
    Set seen = NewSet()
    For r = 1 To UBound(v, 1)
        If Not IsError(v(r, 1)) And Not IsEmpty(v(r, 1)) Then
            k = NormKey(v(r, 1))
            idx = IndexGet(seen, k)
            If idx = 0 Then
                n = n + 1
                IndexPut seen, k, n
                idx = n
                vals(n) = v(r, 1)
            End If
            cnt(idx) = cnt(idx) + 1
        End If
    Next r
    Set ws = NewReport("Benzersiz")
    HeaderRow ws, 1, Array(HeaderOf(t, col), "Kaç kez")
    For r = 1 To n
        ws.Cells(r + 1, 1).Value = KeepText(vals(r))
        ws.Cells(r + 1, 2).Value = cnt(r)
    Next r
    ws.Columns(1).AutoFit
    Exit Sub
Fail:
    Oops
End Sub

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
    Set other = AskCellUI("Karşılaştırılacak listenin sütunundan bir hücre seç. Başka sayfa veya açık dosya olabilir.")
    If other Is Nothing Then Exit Sub
    v = ActiveColumnValues(t, col)
    DataRows other, r1, r2
    o = ColumnArray(other.Worksheet.Range(other.Worksheet.Cells(r1, other.Column), other.Worksheet.Cells(r2, other.Column)))
    Set a = NewSet()
    Set b = NewSet()
    Set ws = NewReport("Karsilastirma")
    HeaderRow ws, 1, Array("Yalnız bu listede", "Yalnız diğer listede", "İkisinde de")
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
                ws.Cells(both + 1, 3).Value = KeepText(v(r, 1))
            Else
                onlyA = onlyA + 1
                ws.Cells(onlyA + 1, 1).Value = KeepText(v(r, 1))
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
            ws.Cells(onlyB + 1, 2).Value = KeepText(o(r, 1))
        End If
    Next r
    ws.Columns("A:C").AutoFit
    Say "Yalnız bu listede: " & onlyA & vbCrLf & "Yalnız diğer listede: " & onlyB & vbCrLf & "İkisinde de: " & both
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_SayfalaraBol()
    ' Sütundaki her değer için ayrı sayfa
    Dim blanks As Long, t As TableCtx, col As Long, v As Variant, r As Long, seen As Object, keys() As String, n As Long, k As String, i As Long, ws As Object, c As Long, tgt As Long, data As Variant, keep As String, nC As Long, safe As String
    On Error GoTo Fail
    keep = mOutMode
    mOutMode = "right"
    If Not GetTable(t) Then
        mOutMode = keep
        Exit Sub
    End If
    mOutMode = keep
    If t.hdrRow = 0 Then
        Say "Tablonun başlık satırı olmalı."
        Exit Sub
    End If
    col = Application.ActiveCell.Column
    v = ActiveColumnValues(t, col)
    Set seen = NewSet()
    ReDim keys(1 To UBound(v, 1))
    For r = 1 To UBound(v, 1)
        If Len(NormKey(v(r, 1))) > 0 Then
            k = CStr(v(r, 1))
            If IndexGet(seen, NormKey(k)) = 0 Then
                n = n + 1
                keys(n) = k
                IndexPut seen, NormKey(k), n
            End If
        Else
            blanks = blanks + 1
        End If
    Next r
    If n > 60 Then
        Say n & " farklı değer var. En çok 60 sayfaya bölünür."
        Exit Sub
    End If
    If Not AskYesUI(n & " sayfa oluşturulacak. Devam edilsin mi?") Then Exit Sub
    Application.ScreenUpdating = False
    nC = t.lastCol - t.firstCol + 1
    data = t.ws.Range(t.ws.Cells(t.firstRow, t.firstCol), t.ws.Cells(t.lastRow, t.lastCol)).Value
    For i = 1 To n
        tgt = 0
        For r = 1 To UBound(v, 1)
            If NormKey(v(r, 1)) = NormKey(keys(i)) Then tgt = tgt + 1
        Next r
        Dim out0 As Variant, o As Long
        ReDim out0(1 To tgt, 1 To nC)
        o = 0
        For r = 1 To UBound(v, 1)
            If NormKey(v(r, 1)) = NormKey(keys(i)) Then
                o = o + 1
                For c = 1 To nC
                    out0(o, c) = data(r, c)
                Next c
            End If
        Next r
        safe = Left$(CleanSheetName(keys(i)), 28)
        Set ws = NewReport(safe)
        t.ws.Range(t.ws.Cells(t.hdrRow, t.firstCol), t.ws.Cells(t.hdrRow, t.lastCol)).Copy ws.Cells(1, 1)
        ws.Range(ws.Cells(2, 1), ws.Cells(tgt + 1, nC)).Value = KeepText(out0)
        For c = 1 To nC
            ws.Range(ws.Cells(2, c), ws.Cells(tgt + 1, c)).NumberFormat = t.ws.Cells(t.firstRow, t.firstCol + c - 1).NumberFormat
        Next c
        ws.Columns.AutoFit
    Next i
    Application.CutCopyMode = False
    Application.ScreenUpdating = True
    t.ws.Activate
    Say n & " sayfa oluşturuldu." & IIf(blanks > 0, " Bu sütunu boş olan " & blanks & " satır sayfalara yazılmadı.", "")
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub

Public Function CleanSheetName(ByVal s As String) As String
    Dim i As Long, ch As String, r As String
    For i = 1 To Len(s)
        ch = Mid$(s, i, 1)
        If InStr("\/?*[]:", ch) = 0 Then r = r & ch
    Next i
    If Len(Trim$(r)) = 0 Then r = "Sayfa"
    CleanSheetName = Trim$(r)
End Function

Public Sub X_PivotAc()
    ' Aylar ayrı sütunlardaysa uzun biçime çevirir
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
    If Not AskTextUI("Soldan kaç sütun sabit kalsın? Geri kalanlar alt alta açılır.", "1", ans) Then Exit Sub
    If Not IsDigitsOnly(ans) Then Exit Sub
    keepN = CLng(ans)
    nC = t.lastCol - t.firstCol + 1
    nR = t.lastRow - t.firstRow + 1
    If keepN < 1 Or keepN >= nC Then Exit Sub
    v = t.ws.Range(t.ws.Cells(t.hdrRow, t.firstCol), t.ws.Cells(t.lastRow, t.lastCol)).Value
    Set ws = NewReport("Uzun")
    For i = 1 To keepN
        ws.Cells(1, i).Value = KeepText(v(1, i))
    Next i
    ws.Cells(1, keepN + 1).Value = "Başlık"
    ws.Cells(1, keepN + 2).Value = "Değer"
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
    ws.Range(ws.Cells(2, 1), ws.Cells(nOut + 1, keepN + 2)).Value = KeepText(out0)
    o = nOut + 1
    ws.Columns.AutoFit
    Application.ScreenUpdating = True
    Say (o - 1) & " satır yazıldı."
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub

Public Sub X_TarihAraligi()
    Dim a As String, b As String, st As String, d1 As Variant, d2 As Variant, c As Object, stepN As Long, n As Long, cur As Double
    On Error GoTo Fail
    If Not AskTextUI("Başlangıç tarihi?", "01.01.2026", a) Then Exit Sub
    If Not AskTextUI("Bitiş tarihi?", "31.01.2026", b) Then Exit Sub
    If Not AskTextUI("Kaç günde bir?", "1", st) Then Exit Sub
    d1 = ParseDateText(a, TypedOrder(a))
    d2 = ParseDateText(b, TypedOrder(b))
    If IsEmpty(d1) Or IsEmpty(d2) Or Not IsDigitsOnly(st) Then
        Say "Tarih veya adım anlaşılamadı."
        Exit Sub
    End If
    stepN = CLng(st)
    If stepN < 1 Or d2 < d1 Then Exit Sub
    If (d2 - d1) / stepN > 100000 Then Exit Sub
    Set c = Application.ActiveCell
    SaveUndo c.Worksheet.Range(c, c.Offset(CLng((d2 - d1) / stepN), 0))
    cur = d1
    Do While cur <= d2
        c.Offset(n, 0).Value = cur
        c.Offset(n, 0).NumberFormat = OtoDF()
        n = n + 1
        cur = cur + stepN
    Loop
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_VeriProfili()
    Dim ws As Object, c As Long, r As Long
    If Not ProfileActive() Then Exit Sub
    On Error GoTo Fail
    Set ws = NewReport("Veri_Profili")
    HeaderRow ws, 1, Array("Sütun", "Tür", "Dolu", "Boş", "Farklı değer", "En küçük", "En büyük")
    For c = 1 To mPN
        Dim rng As Object, filled As Double, total As Double
        Set rng = mPWs.Range(mPWs.Cells(mPFirst, mPCol1 + c - 1), mPWs.Cells(mPLast, mPCol1 + c - 1))
        total = rng.Cells.Count
        filled = Application.WorksheetFunction.CountA(rng)
        r = c + 1
        ws.Cells(r, 1).Value = "'" & mPNames(c)
        ws.Cells(r, 2).Value = KindName(mPKind(c))
        ws.Cells(r, 3).Value = filled
        ws.Cells(r, 4).Value = total - filled
        ws.Cells(r, 5).Value = mPUniq(c)
        If mPKind(c) = K_NUM Then
            ws.Cells(r, 6).Value = mPMin(c)
            ws.Cells(r, 7).Value = mPMax(c)
        ElseIf mPKind(c) = K_DATE Then
            ws.Cells(r, 6).Value = mPMin(c)
            ws.Cells(r, 7).Value = mPMax(c)
            ws.Cells(r, 6).NumberFormat = OtoDF()
            ws.Cells(r, 7).NumberFormat = OtoDF()
        End If
    Next c
    ws.Columns.AutoFit
    Exit Sub
Fail:
    Oops
End Sub

' ---------- Formül denetimi ----------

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
        Say T2("Bu sayfada " & label & " yok.", "No " & label & " on this sheet.")
    Else
        found.Select
        Say found.Cells.Count & " " & label & " seçildi."
    End If
End Sub

Public Sub X_FormulluSec()
    SelectSpecial -4123, Empty, "formüllü hücre"
End Sub
Public Sub X_HataliSec()
    SelectSpecial -4123, 16, "hatalı formül"
End Sub
Public Sub X_SabitSec()
    SelectSpecial 2, Empty, "sabit değerli hücre"
End Sub
Public Sub X_BosSec()
    SelectSpecial 4, Empty, "boş hücre"
End Sub
Public Sub X_MetinSayiSec()
    Dim rng As Object, c As Object, u As Object, n As Long
    On Error GoTo Fail
    For Each c In Application.ActiveSheet.UsedRange.Cells
        If VarType(c.Value) = vbString Then
            If LooksNumeric(CStr(c.Value)) And Not ExpCode(CStr(c.Value)) Then
                If u Is Nothing Then Set u = c Else Set u = Application.Union(u, c)
                n = n + 1
            End If
        End If
    Next c
    If u Is Nothing Then
        Say "Metin olarak kayıtlı sayı yok."
    Else
        u.Select
        Say n & " hücre metin olarak kayıtlı sayı. Sayıya çevir aracını kullanabilirsin."
    End If
    Exit Sub
Fail:
    Oops
End Sub

' Komşu satırların formül deseninden sapan hücreler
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
        Say "Komşularından farklı formül bulunamadı."
    Else
        u.Select
        Say u.Cells.Count & " hücrenin formülü komşularından farklı."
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
    Set rep = NewReport("Denetim")
    HeaderRow rep, 1, Array("Tür", "Sayfa", "Hücre", "Ayrıntı")
    r = 1
    For Each ws In wb.Worksheets
        If ws.Name <> rep.Name Then
            If ws.Visible <> -1 Then
                r = r + 1
                rep.Cells(r, 1).Value = "Gizli sayfa"
                rep.Cells(r, 2).Value = "'" & ws.Name
            End If
            If ws.ProtectContents Then
                r = r + 1
                rep.Cells(r, 1).Value = "Korumalı sayfa"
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
                                rep.Cells(r, 1).Value = "Hatalı formül"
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
                            rep.Cells(r, 1).Value = "Tutarsız formül"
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
            rep.Cells(r, 1).Value = "Dış bağlantı"
            rep.Cells(r, 4).Value = "'" & links(i)
        Next i
    End If
    For Each n In wb.Names
        If InStr(n.RefersTo, "#REF!") > 0 Or InStr(n.RefersTo, "#BAŞV!") > 0 Then
            r = r + 1
            rep.Cells(r, 1).Value = "Bozuk ad"
            rep.Cells(r, 4).Value = "'" & n.Name
        End If
    Next n
    On Error GoTo Fail
    rep.Cells(r + 2, 1).Value = "Toplam formül: " & nF & ", hatalı: " & nE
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
    Say n & " gizli sayfa açıldı."
    Exit Sub
Fail:
    Oops
End Sub

' ---------- Pratik ----------

Public Sub X_RengeGoreSay()
    Dim ref As Object, rng As Object, c As Object, n As Long, tot As Double, col As Long
    On Error GoTo Fail
    Set ref = AskCellUI("Rengi örnek alınacak hücreyi seç.")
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
    Say "Bu renkte " & n & " hücre var. Sayıların toplamı: " & Format$(tot, "#,##0.##")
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

' ---------- Sık kullanılan ek formüller ----------

Private Function ExtraCommands() As Variant
    ' Menü grupları (MenuGroupsBase) bu listelerdeki sıra numarasıyla tanımlı: araya komut eklenirse sonraki bütün komutlar
    ' yanlış gruba kayar (26 Aralık 2026). Yeni komut yalnız bu listenin sonuna eklenir.
    ExtraCommands = Array("F_Bul|BUL: metnin konumu", "F_Oncesi|İşaretten öncesi", "F_Sonrasi|İşaretten sonrası", "F_IlkKelime|İlk kelime", "F_SonKelime|Son kelime", "F_KelimeSay|Kelime sayısı", _
        "F_BosMu|Boş mu", "F_SayiMi|Sayı mı (ESAYIYSA)", "F_Arada|İki değer arasında mı", "F_Esle|Değerleri eşle (iç içe EĞER)", _
        "F_IkiSutun|İki sütun: topla, çıkar, çarp, böl", "F_SatirHesap|Satır hesabı: topla, ortalama, en büyük, en küçük", "F_Karekok|KAREKÖK", "F_Kuvvet|KUVVET", "F_Tavan|TAVANAYUVARLA", "F_Taban|TABANAYUVARLA", _
        "F_AyAdi|Ay adı", "F_GunAdi|Gün adı", "F_YilAy|Yıl ve ay", "F_IsGunuEkle|İŞGÜNÜ: iş günü ekle", "F_TarihYap|TARİH: yıl, ay, günden tarih", "F_Yas|Yaş veya kıdem (yıl)", _
        "F_Kur|Kurla çevir (kuru sen yazarsın)", "F_KdvDahil|KDV dahil tutar", "F_KdvHaric|KDV hariç tutar", "F_Taksit|DEVRESEL_ÖDEME: aylık taksit", _
        "F_EnCok|ENÇOK_OLAN", "F_Varyans|VAR: varyans", "F_Ceyrek1|DÖRTTEBİRLİK: birinci çeyrek", "F_Ceyrek3|DÖRTTEBİRLİK: üçüncü çeyrek", "G_Analiz|Enflasyon, ciro ve bütçe analizi", "G_KupPanel|Filtre panelini kur veya yenile", "G_KupUygula|Filtreleri uygula ve güncelle", "G_KupDegerler|Seçili alanın değerlerini getir", "G_ArsYil|Yılı arşivle", "G_ArsRapor|Arşiv raporu", "G_ArsAnaliz|Arşiv analizi", "G_ArsKlasor|Arşiv klasörü", "G_ArsDemo|Arşiv demosu", "F_EslesmeGeriAl|Eşleşme düzeltmelerini geri al")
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
    Dim a As String
    If Not AskText("Aranan metin?", " ", a) Then Exit Sub
    ColumnFormula "FIND(" & QuoteText(a) & ",{x})", "{h} konum", "0"
End Sub
Public Sub F_Oncesi()
    Dim a As String
    If Not AskText("İşaret?", "-", a) Then Exit Sub
    ColumnFormula "IFERROR(LEFT({x},FIND(" & QuoteText(a) & ",{x})-1),"""")", "{h} öncesi", ""
End Sub
Public Sub F_Sonrasi()
    Dim a As String
    If Not AskText("İşaret?", "-", a) Then Exit Sub
    ColumnFormula "IFERROR(MID({x},FIND(" & QuoteText(a) & ",{x})+" & Len(a) & ",LEN({x})),"""")", "{h} sonrası", ""
End Sub
Public Sub F_IlkKelime()
    ColumnFormula "IFERROR(LEFT(TRIM({x}),FIND("" "",TRIM({x}))-1),TRIM({x}))", "{h} ilk kelime", ""
End Sub
Public Sub F_SonKelime()
    ColumnFormula "TRIM(RIGHT(SUBSTITUTE(TRIM({x}),"" "",REPT("" "",255)),255))", "{h} son kelime", ""
End Sub
Public Sub F_KelimeSay()
    ColumnFormula "IF(TRIM({x})="""",0,LEN(TRIM({x}))-LEN(SUBSTITUTE(TRIM({x}),"" "",""""))+1)", "{h} kelime sayısı", "0"
End Sub
Public Sub F_BosMu()
    ColumnFormula "IF({x}="""",""Boş"",""Dolu"")", "{h} boş mu", ""
End Sub
Public Sub F_SayiMi()
    ColumnFormula "IF(ISNUMBER({x}),""Sayı"",""Değil"")", "{h} sayı mı", ""
End Sub
Public Sub F_Arada()
    Dim a As String, b As String, la As String, lb As String
    If Not AskText("En az?", "0", a) Then Exit Sub
    If Not AskText("En çok?", "100", b) Then Exit Sub
    la = NumberLiteral(a)
    lb = NumberLiteral(b)
    If Len(la) = 0 Or Len(lb) = 0 Then
        Say "Sayı yaz."
        Exit Sub
    End If
    ColumnFormula "IF(AND({x}>=" & la & ",{x}<=" & lb & "),""Evet"",""Hayır"")", "{h} aralıkta mı", ""
End Sub
Public Sub F_Esle()
    Dim rule As String, other As String, f As String, t As TableCtx, col As Long, target As Object, h As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    If Not AskText("Kural: değer:sonuç biçiminde" & vbCrLf & "Örnek: Ege:Batı;Marmara:Kuzey", "", rule) Then Exit Sub
    If Not AskText("Listede olmayanlara ne yazılsın?", "Diğer", other) Then Exit Sub
    f = PairsFormula(RowRef(t, col), rule, other)
    If Len(f) = 0 Then
        Say "Kural anlaşılamadı. Örnek: Ege:Batı;Marmara:Kuzey"
        Exit Sub
    End If
    h = HeaderOf(t, col) & " eşlenmiş"
    Finish NewColumn(t, h, f, "", target), h
    Exit Sub
Fail:
    Oops
End Sub
Public Sub F_IkiSutun()
    Dim t As TableCtx, c1 As Long, c2 As Long, op As String, target As Object, h As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c1 = Application.ActiveCell.Column
    If Not AskText("İşlem? + - * /", "*", op) Then Exit Sub
    op = Trim$(op)
    If Len(op) <> 1 Or InStr("+-*/", op) = 0 Then
        Say "İşlem + - * / olmalı."
        Exit Sub
    End If
    If Not PickSameSheet(t, "İkinci sütundan bir hücre seç.", c2) Then Exit Sub
    h = HeaderOf(t, c1) & " " & op & " " & HeaderOf(t, c2)
    Finish NewColumn(t, h, "=" & RowRef(t, c1) & op & RowRef(t, c2), "", target), h
    Exit Sub
Fail:
    Oops
End Sub
Public Sub F_SatirHesap()
    Dim t As TableCtx, c1 As Long, c2 As Long, c3 As Long, a As String, fn As String, h As String, refs As String, target As Object
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c1 = Application.ActiveCell.Column
    If Not AskText("Hesap? 1 = Topla, 2 = Ortalama, 3 = En büyük, 4 = En küçük", "1", a) Then Exit Sub
    Select Case Trim$(a)
        Case "2": fn = "AVERAGE": h = "Satır ortalaması"
        Case "3": fn = "MAX": h = "Satır en büyüğü"
        Case "4": fn = "MIN": h = "Satır en küçüğü"
        Case Else: fn = "SUM": h = "Satır toplamı"
    End Select
    If Not PickSameSheet(t, "İkinci sütundan bir hücre seç.", c2) Then Exit Sub
    refs = RowRef(t, c1) & "," & RowRef(t, c2)
    If AskYes("Üçüncü sütun da eklensin mi?") Then
        If Not PickSameSheet(t, "Üçüncü sütundan bir hücre seç.", c3) Then Exit Sub
        refs = refs & "," & RowRef(t, c3)
    End If
    Finish NewColumn(t, h, "=" & fn & "(" & refs & ")", "", target), h
    Exit Sub
Fail:
    Oops
End Sub
Public Sub F_Karekok()
    ColumnFormula "SQRT({x})", "{h} karekök", ""
End Sub
Public Sub F_Kuvvet()
    ColumnWithNumber "POWER({x},{n})", "Üs?", "2", "{h} üssü {n}"
End Sub
Public Sub F_Tavan()
    ColumnWithNumber "CEILING({x},{n})", "Hangi katına?", "10", "{h} (tavan)"
End Sub
Public Sub F_Taban()
    ColumnWithNumber "FLOOR({x},{n})", "Hangi katına?", "10", "{h} (taban)"
End Sub
Public Sub F_AyAdi()
    If OtoEN() Then
        ColumnFormula "CHOOSE(MONTH({x}),""January"",""February"",""March"",""April"",""May"",""June"",""July"",""August"",""September"",""October"",""November"",""December"")", "{h} month name", ""
    Else
        ColumnFormula "CHOOSE(MONTH({x}),""Ocak"",""Şubat"",""Mart"",""Nisan"",""Mayıs"",""Haziran"",""Temmuz"",""Ağustos"",""Eylül"",""Ekim"",""Kasım"",""Aralık"")", "{h} ay adı", ""
    End If
End Sub
Public Sub F_GunAdi()
    ColumnFormula "CHOOSE(WEEKDAY({x},2),""Pazartesi"",""Salı"",""Çarşamba"",""Perşembe"",""Cuma"",""Cumartesi"",""Pazar"")", "{h} gün adı", ""
End Sub
Public Sub F_YilAy()
    ColumnFormula "YEAR({x})&""-""&RIGHT(""0""&MONTH({x}),2)", "{h} yıl-ay", ""
End Sub
Public Sub F_IsGunuEkle()
    ColumnWithNumber "WORKDAY({x},{n})", "Kaç iş günü?", "5", "{h} +{n} iş günü"
End Sub
Public Sub F_TarihYap()
    Dim t As TableCtx, c1 As Long, c2 As Long, c3 As Long, target As Object
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c1 = Application.ActiveCell.Column
    If Not PickSameSheet(t, HeaderOf(t, c1) & " yıl kabul edildi. Ay sütunundan bir hücre seç.", c2) Then Exit Sub
    If Not PickSameSheet(t, "Gün sütunundan bir hücre seç.", c3) Then Exit Sub
    Finish NewColumn(t, "Tarih", "=DATE(" & RowRef(t, c1) & "," & RowRef(t, c2) & "," & RowRef(t, c3) & ")", OtoDF(), target), "Tarih"
    Exit Sub
Fail:
    Oops
End Sub
Public Sub F_Yas()
    ColumnFormula "DATEDIF({x},TODAY(),""y"")", "{h} yıl", "0"
End Sub
Private Sub ColumnWithLiteral(ByVal tpl As String, ByVal prompt As String, ByVal def As String, ByVal headerFmt As String)
    Dim n As String, L As String
    If Not AskText(prompt, def, n) Then Exit Sub
    L = NumberLiteral(n)
    If Len(L) = 0 Then
        Say "Sayı yaz."
        Exit Sub
    End If
    ColumnFormula Replace(tpl, "{n}", L), headerFmt, ""
End Sub
Public Sub F_Kur()
    ColumnWithLiteral "{x}*{n}", "Kur?", "32,5", "{h} (çevrilmiş)"
End Sub
Public Sub F_KdvDahil()
    ColumnWithLiteral "{x}*(1+{n}/100)", "KDV yüzdesi?", "20", "{h} KDV dahil"
End Sub
Public Sub F_KdvHaric()
    ColumnWithLiteral "{x}/(1+{n}/100)", "KDV yüzdesi?", "20", "{h} KDV hariç"
End Sub
Public Sub F_Taksit()
    Dim r As String, n As String, lr As String
    If Not AskText("Aylık faiz yüzdesi?", "3", r) Then Exit Sub
    If Not AskText("Kaç ay?", "12", n) Then Exit Sub
    lr = NumberLiteral(r)
    If Len(lr) = 0 Or Not IsDigitsOnly(n) Or Len(n) = 0 Then
        Say "Faiz ve ay sayı olmalı."
        Exit Sub
    End If
    ColumnFormula "PMT(" & lr & "/100," & n & ",-{x})", "{h} taksit", "#,##0.00"
End Sub
Public Sub F_EnCok()
    SummaryRow "MODE", "En çok tekrar eden"
End Sub
Public Sub F_Varyans()
    SummaryRow "VAR", "Varyans"
End Sub
Public Sub F_Ceyrek1()
    QuartileRow 1, "1. çeyrek"
End Sub
Public Sub F_Ceyrek3()
    QuartileRow 3, "3. çeyrek"
End Sub
Private Sub QuartileRow(ByVal q As Long, ByVal label As String)
    Dim t As TableCtx, c As Long, rowN As Long, L As String
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    c = Application.ActiveCell.Column
    rowN = t.lastRow + 1
    If Len(CStr(t.ws.Cells(rowN, c).Formula)) > 0 Then
        Say "Tablonun hemen altındaki hücre dolu."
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

' ---------- Analiz: enflasyonlu geçen yıl, Gider/Ciro, bütçe ----------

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
    names = Array("ocak", "subat", "mart", "nisan", "mayis", "haziran", "temmuz", "agustos", "eylul", "ekim", "kasim", "aralik", "january", "february", "march", "april", "may", "june", "july", "august", "september", "october", "november", "december")
    For i = 0 To 23
        If s = names(i) Or (Len(s) = 3 And s = Left$(names(i), 3)) Then
            MonthOfValue = (i Mod 12) + 1
            Exit Function
        End If
    Next i
End Function

Private Function RowPeriod(ByVal d As Variant, ByVal yv As Variant, ByVal useYear As Boolean, ByRef y As Long, ByRef m As Long, ByVal dOrd As String) As Boolean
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
        p = ParseDateText(CStr(d), dOrd)
        If IsEmpty(p) Then Exit Function
        d = p
    End If
    If Not IsNumeric(CDbl(d)) Then Exit Function
    If CDbl(d) < 1 Then Exit Function
    y = Year(CDate(CDbl(d)))
    m = Month(CDate(CDbl(d)))
    RowPeriod = True
End Function

' 1-12: geçen yıl, 13-24: bu yıl. Y = 0 ise yalnız en büyük yılı bulur
Private Function ReadMonthly(ByVal valC As Object, ByVal dateC As Object, ByVal yearC As Object, ByVal fC As Object, ByVal fVals As String, ByVal YY As Long, ByRef sumA() As Double, ByRef cntA() As Long) As Long
    Dim ws As Object, r1 As Long, r2 As Long, va As Variant, da As Variant, ya As Variant, fa As Variant, r As Long, y As Long, m As Long, idx As Long, v As Variant, maxY As Long, yv As Variant, ok As Boolean, dOrd As String
    ReDim sumA(1 To 24)
    ReDim cntA(1 To 24)
    Set ws = valC.Worksheet
    DataRows valC, r1, r2
    va = ColumnArray(ws.Range(ws.Cells(r1, valC.Column), ws.Cells(r2, valC.Column)))
    da = ColumnArray(ws.Range(ws.Cells(r1, dateC.Column), ws.Cells(r2, dateC.Column)))
    dOrd = DateOrderOf(da, 1, UBound(da, 1))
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
            If RowPeriod(da(r, 1), yv, Not yearC Is Nothing, y, m, dOrd) Then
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
    Set valC = AskCellUI(label & ": tutar sütunundan bir hücre seç. Başka açık dosya da olabilir.")
    If valC Is Nothing Then Exit Function
    If AskYesUI(label & ": tarih tek sütunda mı?" & vbCrLf & "Evet: tarih sütunu. Hayır: yıl ve ay ayrı sütunlarda.") Then
        Set dateC = AskCellUI(label & ": tarih sütunundan bir hücre seç.")
        If dateC Is Nothing Then Exit Function
    Else
        Set yearC = AskCellUI(label & ": yıl sütunundan bir hücre seç.")
        If yearC Is Nothing Then Exit Function
        Set dateC = AskCellUI(label & ": ay sütunundan bir hücre seç.")
        If dateC Is Nothing Then Exit Function
    End If
    If AskYesUI(label & ": yalnız belirli satırlar mı alınsın? Örnek: Tür sütununda Opex.") Then
        Set fC = AskCellUI(label & ": süzülecek sütundan bir hücre seç.")
        If fC Is Nothing Then Exit Function
        If Not AskTextUI("Hangi değerler? Birden çoksa ; ile ayır.", "", fVals) Then Exit Function
    End If
    PickSource = True
End Function

Public Function InfDivisor(ByRef vals() As Double, ByRef cnt() As Long, ByVal kind As Long, ByVal scaleNo As Long) As Double
    ' scaleNo: 1 otomatik, 2 yüzde, 3 oran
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

' kind: 1 endeks, 2 yıllık %, 3 aylık %. Yoksa -1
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
    HeaderRowAt ws, r, 1, Array("Dönem", "Çeyrek", "Geçen yıl", "Enf. çarpanı", "Enflasyonlu geçen yıl", "Bu yıl", "İyileşme tutarı", "İyileşme oranı", "Nominal değişim", "Ciro", "Gider/Ciro", "Geçen yıl ciro", "Geçen yıl Gider/Ciro", "Bütçe gideri", "Bütçe cirosu", "Bütçe Gider/Ciro", "Bütçeye fark (puan)", "Bütçe sapması", "Sapma %", "Kapanan ay", "Ciro var", "GY ciro var", "Bütçe ciro var", "Enf var")
End Sub

Public Sub G_Analiz()
    Dim cV As Object, cD As Object, cY As Object, cF As Object, fv As String, a() As Double, an() As Long, p() As Double, pn() As Long, inf() As Double, infN() As Long, rv() As Double, rn() As Long, bc() As Double, bn() As Long, br() As Double, brn() As Long
    Dim YY As Long, ans As String, kind As Long, scaleNo As Long, div As Double, fixedRate As Double, hasRev As Boolean, hasB As Boolean, hasBR As Boolean, hasInf As Boolean, m As Long, r As Long, s As String, ws As Object, f As Double, maxY As Long, nm As Variant, L As String, cols As Variant, i As Long
    Dim pV As Object, pD As Object, pY As Object, pF As Object, pf0 As String, sameP As Boolean
    On Error GoTo Fail
    If Not PickSource("Gerçekleşen (maliyet)", cV, cD, cY, cF, fv) Then Exit Sub
    maxY = ReadMonthly(cV, cD, cY, cF, fv, 0, a, an)
    If maxY = 0 Then
        Say "Seçilen sütunlardan tarih ve tutar okunamadı."
        Exit Sub
    End If
    If Not AskTextUI("Hangi yıl analiz edilsin?", CStr(maxY), ans) Then Exit Sub
    If Not IsDigitsOnly(Trim$(ans)) Or Len(Trim$(ans)) <> 4 Then Exit Sub
    YY = CLng(Trim$(ans))
    ReadMonthly cV, cD, cY, cF, fv, YY, a, an
    sameP = True
    If AskYesUI((YY - 1) & " gerçekleşeni başka bir tabloda mı?") Then
        sameP = False
        If Not PickSource((YY - 1) & " gerçekleşeni", pV, pD, pY, pF, pf0) Then Exit Sub
        ReadMonthly pV, pD, pY, pF, pf0, YY, p, pn
    End If
    ' Enflasyon
    If Not AskTextUI("Enflasyon nasıl verili?" & vbCrLf & "1 = Endeks" & vbCrLf & "2 = Yıllık % değişim" & vbCrLf & "3 = Aylık % değişim" & vbCrLf & "4 = Tek oran yazacağım", "1", ans) Then Exit Sub
    kind = AnswerNo(ans, 4, 1)
    If kind = 4 Then
        If Not AskTextUI("Yıllık enflasyon yüzdesi?", "50", ans) Then Exit Sub
        If Len(NumberLiteral(ans)) = 0 Then
            Say "Sayı yaz."
            Exit Sub
        End If
        fixedRate = Val(NumberLiteral(ans))
    Else
        If Not PickSource("Enflasyon", cV, cD, cY, cF, fv) Then Exit Sub
        ReadMonthly cV, cD, cY, cF, fv, YY, inf, infN
        scaleNo = 1
        If kind <> 1 Then
            If Not AskTextUI("Değerlerin biçimi?" & vbCrLf & "1 = Otomatik anla" & vbCrLf & "2 = 65 demek %65" & vbCrLf & "3 = 0,65 demek %65", "1", ans) Then Exit Sub
            scaleNo = AnswerNo(ans, 3, 1)
        End If
        div = InfDivisor(inf, infN, kind, scaleNo)
    End If
    If AskYesUI("Ciro verisi eklensin mi? (Gider/Ciro oranı için)") Then
        If Not PickSource("Ciro", cV, cD, cY, cF, fv) Then Exit Sub
        ReadMonthly cV, cD, cY, cF, fv, YY, rv, rn
        hasRev = True
    End If
    If AskYesUI("Bütçe gideri eklensin mi?") Then
        If Not PickSource("Bütçe gideri", cV, cD, cY, cF, fv) Then Exit Sub
        ReadMonthly cV, cD, cY, cF, fv, YY, bc, bn
        hasB = True
        If AskYesUI("Bütçe cirosu eklensin mi? (Bütçe Gider/Ciro için)") Then
            If Not PickSource("Bütçe cirosu", cV, cD, cY, cF, fv) Then Exit Sub
            ReadMonthly cV, cD, cY, cF, fv, YY, br, brn
            hasBR = True
        End If
    End If
    Application.ScreenUpdating = False
    Set ws = NewReport("Analiz")
    ws.Range("A1").Value = "Analiz " & YY
    ws.Range("A2").Value = "İyileşme oranı = (enflasyonlu geçen yıl - bu yıl) / enflasyonlu geçen yıl. Girdiler değer, hesaplar formüldür. Çeyrek ve yılda yalnız gerçekleşeni olan aylar kıyaslanır."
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
    ws.Range("A20").Value = "Çeyreklik (yalnız kapanan aylar)"
    AnalizHead ws, 21
    For i = 1 To 4
        AnalizRoll ws, 21 + i, i, i & ". çeyrek"
    Next i
    ws.Range("A27").Value = "Yıllık (yalnız kapanan aylar)"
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
    ch.ChartTitle.Text = "Enflasyonlu geçen yıl ve bu yıl"
    ch.HasLegend = True
    Set co = ws.ChartObjects.Add(x + 470, y, 460, 240)
    Set ch = co.Chart
    ch.ChartType = 51
    Set se = ch.SeriesCollection.NewSeries
    se.Name = "İyileşme oranı"
    se.Values = ws.Range("H6:H17")
    se.XValues = ws.Range("A6:A17")
    ch.HasTitle = True
    ch.ChartTitle.Text = "İyileşme oranı"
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
            se.Name = "Bütçe"
            se.Values = ws.Range("P6:P17")
        End If
        ch.HasTitle = True
        ch.ChartTitle.Text = "Gider/Ciro oranı"
        ch.HasLegend = True
    End If
    On Error GoTo 0
End Sub

' ---------- Küp filtre paneli: alanları listeler, yazılan filtreleri uygular, yeniler ----------
' Sütunlar: A Küp, B Alan, C Teknik ad, D Kullanım, E Mevcut değer, F Yeni değer, G Durum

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
        Case 1: KupOrient = "Satır"
        Case 2: KupOrient = "Sütun"
        Case 3: KupOrient = "Rapor filtresi"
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

' Bağlantı başına bir kez listelenir; kullanılan alanlar önce gelir
Public Sub G_KupPanel()
    Dim wb As Object, ws As Object, sh As Object, pt As Object, cf As Object, r As Long, conn As String, seen As String, keepK() As String, keepV() As String, nK As Long, last As Long, i As Long, pass As Long, key As String, nPt As Long, skip As Long, listed As String
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Set ws = FindInBook(wb.Worksheets(1), "Kup_Panel")
    If Not ws Is Nothing Then
        ' Yazılmış değerler korunur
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
    HeaderRowAt ws, 5, 1, Array("Küp", "Alan", "Teknik ad", "Kullanım", "Mevcut değer", "Yeni değer", "Durum")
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
        Say "Bu dosyada küp bağlantılı PivotTable bulunamadı."
    ElseIf skip > 0 Then
        Say skip & " PivotTable küp bağlantılı olmadığı için listeye girmedi."
    End If
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub

Private Sub KupPanelFormat(ByVal ws As Object, ByVal r As Long)
    On Error Resume Next
    ws.Range("A1").Value = "Küp filtreleri"
    ws.Range("A1").Font.Size = 16
    ws.Range("A1").Font.Bold = True
    ws.Range("A2").Value = "Sarı sütuna değer yaz. Birden çok değeri ; ile ayır. Filtreyi kaldırmak için Tümü yaz. Boş satıra dokunulmaz. Güncellenen veri arşive de yazılır."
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
    AddActionButton ws, "dugme_uygula", "Uygula ve güncelle", ws.Range("A3").Left + 4, ws.Range("A3").Top, 150, "G_KupUygula"
    AddActionButton ws, "dugme_deger", "Seçili alanın değerlerini getir", ws.Range("B3").Left + 4, ws.Range("B3").Top, 190, "G_KupDegerler"
    AddActionButton ws, "dugme_oku", "Alanları yeniden oku", ws.Range("C3").Left + 4, ws.Range("C3").Top, 150, "G_KupPanel"
    AddActionButton ws, "dugme_yil", "Yılı arşivle", ws.Range("E3").Left + 4, ws.Range("E3").Top, 120, "G_ArsYil"
    AddActionButton ws, "dugme_rapor", "Arşiv raporu", ws.Range("F3").Left + 4, ws.Range("F3").Top, 120, "G_ArsRapor"
    ws.Rows(3).RowHeight = 26
    ws.Activate
    Application.ActiveWindow.FreezePanes = False
    ws.Range("A6").Select
    Application.ActiveWindow.FreezePanes = True
    Application.ActiveWindow.DisplayGridlines = False
    On Error GoTo 0
End Sub

' Yazılanı küp üyelerine çevirir; bulunamayan varsa miss dolar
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
        KupApplyOne = "Değer bulunamadı: " & miss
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
        Say "Önce filtre panelini kur."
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
                ws.Cells(r, 7).Value = "'" & nPt & " PivotTable uygulandı"
                ws.Cells(r, 7).Font.Color = RGB(10, 122, 85)
                nOk = nOk + 1
            End If
            If InStr(vbLf & conns, vbLf & conn & vbLf) = 0 Then conns = conns & conn & vbLf
        End If
    Next r
    ' Yalnız filtresi değişen değil, paneldeki bütün küpler yenilenir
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
                sum = sum & vbCrLf & p(i) & ": yenilenemedi (" & one & ")"
            Else
                nRef = nRef + 1
            End If
        End If
    Next i
    ' Mevcut değer sütunu güncellenir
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
    ' Çekilen veri arşive yazılır (önce yedek); arşiv hatası filtre sonucunu bozmaz
    arc = ArsAfterApply(wb, conns)
    Say nOk & " filtre uygulandı, " & nBad & " filtre uygulanamadı. " & nRef & " küp yenilendi." & sum & IIf(Len(arc) > 0, vbCrLf & arc, "")
    Exit Sub
Fail:
    Application.Cursor = -4143
    Application.ScreenUpdating = True
    Oops
End Sub

' Seçili satırın alanındaki değerleri açılır liste yapar
Public Sub G_KupDegerler()
    Dim wb As Object, ws As Object, r As Long, conn As String, tech As String, sh As Object, pt As Object, target As Object, cf As Object, pf As Object, added As Boolean, wsL As Object, it As Object, n As Long, col As Long, lim As Boolean
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Set ws = Application.ActiveSheet
    If ws.Name <> "Kup_Panel" Then Exit Sub
    r = Application.ActiveCell.Row
    If r < 6 Or Len(CStr(ws.Cells(r, 3).Value)) = 0 Then
        Say "Önce listeden bir alan satırı seç."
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
    Say IIf(lim, "İlk 2.000 değer listelendi, diğerlerini elle yazabilirsin.", n & " değer listelendi. Sarı hücredeki oktan seçebilirsin.")
    Exit Sub
Fail:
    Application.Cursor = -4143
    Application.ScreenUpdating = True
    Oops
End Sub
