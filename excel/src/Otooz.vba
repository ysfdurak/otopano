Attribute VB_Name = "Otooz"
Option Explicit
' ---------- Yönetici özeti (Excel): veriyi tanı, kuralla özet sayfası kur ----------
' HTML'deki ozet.js ile aynı kurallar. Roller sütun adlarından değil, değerlerden çıkarılır;
' adlar yalnızca etiket olarak kullanılır. Kartlar, cümle ve tablolar canlı formüldür.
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
Private oRSm As Long
' Fark grafiği: süzgeç değişince eksiye düşebilir, ekseni sıfıra sabitlenmez
Private oFark As Boolean
Private oRDen(1 To 2) As Long
Private oRPct(1 To 2) As Boolean
Private oNX As Long
Private oLow As Boolean
Private oSeries As Boolean
Private oTimed As Boolean
Private oRows As Long
Private oAgg As String
Private mOS As Object
Private mOzAlertRow As Long
' Satırları göster komutu için: per (dönem aralığı), eq (rapor tarihi), boş (tarih süzgeci yok)
Private mOzDrill As String
' Kırılım sırası: bu dönemin değeri (grafikteki değer) önce gelsin
Private mBrkDv As Variant
' Özet sayfasındaki sütun adları (yeni satırlar özete girsin diye aralık adla, son dolu satıra kadar)
Private mOzNames() As String
Private mOzNmN As Long
Private mOzNoNm As Boolean
Private mOzLastNm As String
Private mBrkLo As Double
Private mBrkHi As Double
' Kayıt defteri yoksa (ör. LibreOffice) önceki rapor bu oturumda tutulur
Private mOzReg As String
Private oFDim(1 To 3) As Long
Private oFCell(1 To 3) As String
Private oNF As Long
Private oTotCol As Long
Private oSkip() As Boolean
Private oNSkip As Long
Private oClosed As Long
Private oClosedV As String
' Aykırı satırlar (tarayıcıdaki dropOutliers ile aynı kural): sütun ve değer çiftleri, $B$4 Hariç/Dahil seçimine bağlı
Private oNOut As Long
Private oOutC() As Long
Private oOutV() As Double
Private oNotes As String
Private oNV() As Variant
Private oSt() As Double
Private oXAgg(1 To 4) As String
' Sayının anlamı (25 Aralık 2026, tarayıcıdaki meaningPass ve conf ile aynı kurallar)
Private oNa() As Boolean
Private oCum() As Boolean
Private oUns() As Boolean
Private oNaN As Long
Private oKnown As Boolean
Private oConfWhy As String
Private oForceCount As Boolean
Private oSemNote As String
Private oAsked As Boolean
' Kanıt kuralı ve kapı (26 Aralık 2026, tarayıcıdaki ozRoles ile aynı): koordinat işareti, dağılım önbelleği, hangi kanıtla emin olundu
Private oGeo() As Boolean
Private oShp() As Integer
Private oConfBy As String
Private oTplName As String
Private oTplInfo As String
Private tA(1 To 13) As Long
Private tDims(1 To 4) As Long
Private tND As Long
' Karışık para birimi: sütun ve gösterilen para birimi
Private oCur As Long
Private oCurV As String
' Süzgeç para birimi değil gösterge: satırlar birbiriyle toplanmaz
Private oInd As Boolean
' Raporun kendi toplamlarının denetimi (Otodenet)
Private mDnOk As Long
Private mDnBad As Long
Private mDzErr As String
Private mDzClk As String
Private mDrp() As Boolean
Private mPar() As Boolean
Private mUpR() As Long
Private mNDrp As Long
Private mNPar As Long
Private mDnText As String
Private mDnRow As Long
Private mDnCol As Long
Private mDnOnly As Boolean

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
    ' ERROR, UNKNOWN, n/a gibi eksik değer işaretleri kırılımda ayrı bir değer sayılmaz (tarayıcıdaki gibi)
    If VarType(v) = vbString Then
        If IsMissingToken(CStr(v)) Then Exit Function
    End If
    OzKey = CStr(v)
End Function

' ---------- Değerlerden rol ----------
' oSt(c, k): 1 adet, 2 toplam, 3 ortalama, 4 en küçük, 5 en büyük, 6 tam sayı payı, 7 yuvarlak (100'ün katı) payı, 8 sayılar sayıya mı (1/0)
Private Sub OzPrep()
    Dim c As Long
    oRows = mPLast - mPFirst + 1
    ReDim oNV(1 To mPN)
    ReDim oSt(1 To mPN, 1 To 9)
    ReDim oNa(1 To mPN)
    ReDim oCum(1 To mPN)
    ReDim oUns(1 To mPN)
    ReDim oGeo(1 To mPN)
    ReDim oShp(1 To mPN)
    oNaN = mPN
    For c = 1 To mPN
        If mPKind(c) = K_NUM Or mPKind(c) = K_CAT Or mPKind(c) = K_DATE Then OzPrepCol c
    Next c
End Sub

' Her sütun kendi dizisini alır (dizi her çağrıda yeni kurulur)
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
            ' Sayı sayılan sütunda tek tük yazı ("bilinmiyor") boş geçilir; yeri nottadır. Bütün sütunu düşürünce özet
            ' gerçek Excel'de 13 ile duruyordu (28 Aralık 2026)
            If mPKind(c) <> K_NUM Then
                If Len(Trim$(OzKey(v(i)))) > 0 Then bad = True
            End If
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

' Oran ya da yüzde gibi duran ölçü: toplanmaz, ortalaması alınır
Private Function OzRate(ByVal c As Long) As Boolean
    If Not OzOk(c) Then Exit Function
    If oSt(c, 4) < 0 Then Exit Function
    OzRate = ((oSt(c, 5) <= 1 And oSt(c, 6) < 0.9) Or (oSt(c, 5) <= 100 And oSt(c, 6) < 0.7))
End Function

' Toplanınca anlamı kalmayan ölçüler (tarayıcıdaki NONADD_PREFIX ile aynı liste): başlık söylüyorsa ortalama alınır
Private Function OzNonAdd(ByVal c As Long) As Boolean
    Dim t As String, w As Variant
    ' Değerden gelen işaret (birikimli, kırılımın özelliği, puan) başlıktan önce gelir
    If c >= 1 And c <= oNaN Then
        If oNa(c) Then
            OzNonAdd = True
            Exit Function
        End If
    End If
    If InStr(CStr(mPWs.Cells(mPFirst, mPCol1 + c - 1).NumberFormat), "%") > 0 Then
        OzNonAdd = True
        Exit Function
    End If
    t = DzWords(SplitCamel(mPNames(c)))
    For Each w In Array("oran", "rate", "ratio", "yuzde", "percent", "puan", "skor", "score", "marj", "margin", "ortalama", "avg", "average", "mean", "sicaklik", "temp", "derece", "nps", "kidem", "tenure", "doluluk", "verim", "yas ", "age ")
        If InStr(t, " " & w) > 0 Then
            OzNonAdd = True
            Exit Function
        End If
    Next w
    ' Tarayıcıdaki NONADD_TOK (tam sözcük) ve MEAN_NOSUM (panonun ortalamasını aldığı ölçü özette de toplanmaz)
    For Each w In Array("not", "notu", "grade", "csat", "memnuniyet", "ilerleme", "progress", "tamamlanma", "oee", "bounce", "boy")
        If InStr(t, " " & w & " ") > 0 Then
            OzNonAdd = True
            Exit Function
        End If
    Next w
    For Each w In Array("fiyat", "price", "maas", "salary", "kilo", "agirlik", "weight", "height")
        If InStr(t, " " & w) > 0 Then
            OzNonAdd = True
            Exit Function
        End If
    Next w
    ' Birim fiyat ve birim maliyet toplanmaz
    If InStr(t, " birim") > 0 Or InStr(t, " unit") > 0 Then
        For Each w In Array("fiyat", "price", "maliyet", "cost")
            If InStr(t, " " & w) > 0 Then OzNonAdd = True
        Next w
    End If
End Function

' Para sütunu: adedin ciroya yüzdesi anlamsızdır, adet başına ciro okunur (web'deki ozMoney ile aynı)
Private Function OzMoney(ByVal c As Long) As Boolean
    Dim t As String, w As Variant, f As String
    f = CStr(mPWs.Cells(mPFirst, mPCol1 + c - 1).NumberFormat)
    If InStr(f, ChrW(8378)) > 0 Or InStr(f, "$") > 0 Or InStr(f, ChrW(8364)) > 0 Or InStr(f, ChrW(163)) > 0 Then
        If InStr(f, "[$-") = 0 Then
            OzMoney = True
            Exit Function
        End If
    End If
    t = " " & Trim(DzWords(SplitCamel(mPNames(c)))) & " "
    For Each w In Array("ciro", "tutar", "gelir", "gider", "maliyet", "hasilat", "bedel", "kazanc", "revenue", "sales", "amount", "cost", "turnover", "income", "spend", "tl", "try", "usd", "eur")
        If InStr(t, " " & w & " ") > 0 Then
            OzMoney = True
            Exit Function
        End If
    Next w
End Function

' Doğum tarihi kişinin özelliğidir, olay ya da son hareket değil
Private Function OzBirth(ByVal c As Long) As Boolean
    Dim t As String
    t = DzWords(SplitCamel(mPNames(c)))
    OzBirth = (InStr(t, " dogum") > 0 Or InStr(t, " birth") > 0 Or InStr(t, " dob") > 0)
End Function

' Son haftada eksik kalan çalışma günü sayısı; alışkanlık çıkarılamıyorsa -1 (tarayıcıdaki weekGap ile aynı).
' Pazarı hep dolu olan veride pazar eksikse hafta yarımdır; hafta sonu hiç çalışılmıyorsa cuma biten hafta tamdır.
Private Function OzWeekGap(ByRef dv As Variant, ByVal mn As Double, ByVal mx As Double, ByVal wk As Double) As Long
    Dim has() As Boolean, i As Long, x As Double, d As Long, a As Long, b As Long, w As Long, seen(1 To 7) As Long, tot(1 To 7) As Long, act(1 To 7) As Boolean, ok As Boolean
    a = Int(mn)
    b = Int(mx)
    ReDim has(0 To b - a + 1)
    For i = 1 To oRows
        If Not oSkip(i) Then
            If OzNum(dv(i), x) Then
                If Int(x) >= a And Int(x) <= b Then has(Int(x) - a) = True
            End If
        End If
    Next i
    For d = a To Int(wk) - 1
        w = Weekday(CDate(d), 2)
        tot(w) = tot(w) + 1
        If has(d - a) Then seen(w) = seen(w) + 1
    Next d
    For w = 1 To 7
        If tot(w) >= 3 And seen(w) >= tot(w) * 0.7 Then
            act(w) = True
            ok = True
        End If
    Next w
    OzWeekGap = -1
    If Not ok Then Exit Function
    OzWeekGap = 0
    For d = b + 1 To Int(wk) + 6
        If act(Weekday(CDate(d), 2)) Then OzWeekGap = OzWeekGap + 1
    Next d
End Function

' Satırlar bu sütuna göre mi sıralı? Kayıt tablosu olay tarihiyle dizilir (tarayıcıdaki sorted ile aynı)
Private Function OzSorted(ByVal c As Long) As Double
    Dim v As Variant, i As Long, x As Double, p As Double, has As Boolean, n As Long, up As Long, dn As Long, ok As Boolean
    v = OzCol(c)
    For i = 1 To oRows
        ok = OzNum(v(i), x)
        If Not ok And mPKind(c) = K_ID And Not IsError(v(i)) Then
            If Len(CStr(v(i))) > 0 And DzDigits(CStr(v(i))) Then
                x = Val(CStr(v(i)))
                ok = True
            End If
        End If
        If ok Then
            If has Then
                n = n + 1
                If x >= p Then up = up + 1
                If x <= p Then dn = dn + 1
            End If
            p = x
            has = True
        End If
    Next i
    If up < dn Then up = dn
    If n < 9 Then Exit Function
    If up >= n * 0.98 Then OzSorted = up / n
End Function

' Ana ölçü olmaya en son aday: oran/puan gibi toplanmayanlar ve süreler
Private Function OzLate(ByVal c As Long) As Long
    Dim t As String, w As Variant
    If OzNonAdd(c) Then
        OzLate = 2
        Exit Function
    End If
    t = DzWords(SplitCamel(mPNames(c)))
    For Each w In Array("sure", "duration", "dk", "sn", "dakika", "saniye")
        If InStr(t, " " & w) > 0 Then OzLate = 1
    Next w
End Function

' Ortalaması alınacak ölçü: oran gibi ya da kesirli, pozitif ve dar dağılımlı bir ölçüm (süre, sıcaklık gibi)
Private Function OzMeanLike(ByVal c As Long) As Boolean
    If OzNonAdd(c) Then
        OzMeanLike = True
    ElseIf OzRate(c) Then
        OzMeanLike = True
    ElseIf DnSumName(c) Then
        OzMeanLike = False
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

' Kırılımın ana ölçüyü açıklama payı (gruplar arası varyans / toplam varyans)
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

' İleri tarih payı: değerlerin ne kadarı öteki tarihlerin (yoksa bugünün) ötesinde
Private Function OzFut(ByVal c As Long) As Double
    Dim d As Long, ref As Double, has As Boolean, v As Variant, i As Long, n As Long, k As Long
    For d = 1 To mPN
        If d <> c And mPKind(d) = K_DATE And OzOk(d) And Not OzBirth(d) Then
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

' Kapanmış işler (Bitti, Teslim edildi, İptal) geciken ya da yaklaşan sayılmaz (tarayıcıdaki OZ_CLOSED ile aynı)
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
    If oClosed > 0 Then OzNoteAdd T2(mPNames(oClosed) & " sütununda " & Replace(oClosedV, "|", ", ") & " yazan satırlar geciken ya da yaklaşan sayılmadı.", "Rows with " & Replace(oClosedV, "|", ", ") & " in " & mPNames(oClosed) & " were not counted as late or upcoming.")
End Sub

' Tarih sütununun kapsaması: farklı gün sayısı / ilk ile son gün arası gün sayısı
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

' Durum görüntüsü: her kalem bir günde en çok bir kez yazılır, yani farklı (gün, kalem) çifti satır sayısına yakındır.
' Satış satırlarında kalem gün içinde tekrar eder; 84.711 satırlık satış fatura ve gün sayısı tuttuğu için durum listesi sanılıyordu (23 Aralık 2026)
Private Function OzSnap(ByVal d As Long, ByVal c As Long) As Boolean
    Dim vd As Variant, vc As Variant, i As Long, x As Double, k As String, m As Object, n As Long, u As Long
    vd = OzCol(d)
    vc = OzCol(c)
    Set m = NewSet()
    For i = 1 To oRows
        k = OzKey(vc(i))
        If Len(k) > 0 Then
            If OzNum(vd(i), x) Then
                n = n + 1
                k = CStr(Int(x)) & "|" & k
                If IndexGet(m, k) = 0 Then
                    u = u + 1
                    IndexPut m, k, u
                End If
            End If
        End If
    Next i
    If n > 0 Then OzSnap = (u >= n * 0.9)
End Function

'  c sütununun her değeri p sütununda tek bir değere mi denk geliyor (harf ve boşluk farkı sayılmaz)?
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

' Başlıklar anlamlıysa rolün adı da uymalı ("Old Rank, SF altında" gibi saçma eşik çıkmasın). k: 1 eşik, 2 miktar, 3 birim değer
Private Function OzSaid(ByVal c As Long, ByVal k As Long) As Boolean
    Dim s As String, w As Variant, a As Variant
    s = DzWords(SplitCamel(mPNames(c)))
    If k = 1 Then
        a = Array("min", "asgari", "kritik", "emniyet", "esik", "limit", "guvenlik", "alt", "reorder", "safety", "threshold", "siparis", "sinir", "hedef", "maks", "max")
    ElseIf k = 2 Then
        a = Array("stok", "adet", "aded", "miktar", "mevcut", "eldeki", "qty", "quant", "stock", "hand", "envanter", "koli", "palet", "sayi", "count", "birim")
    Else
        a = Array("fiyat", "price", "maliyet", "cost", "birim", "unit", "deger", "value")
    End If
    For Each w In a
        If InStr(s, " " & w) > 0 Then OzSaid = True
    Next w
End Function

' Dosya stok ya da bakiye görüntüsü mü; plainH: başlıklar Sütun 1, Sütun 2 gibi, ada bakılamaz
Private Function OzStocky(ByRef plainH As Boolean) As Boolean
    Dim c As Long, n As Long, s As String, w As Variant
    For c = 1 To mPN
        s = Trim$(DzWords(SplitCamel(mPNames(c))))
        For Each w In Array("sutun ", "column ", "col ", "alan ", "field ", "kolon ")
            If Left$(s, Len(w)) = w And DzDigits(Mid$(s, Len(w) + 1)) Then n = n + 1
        Next w
        If UBound(Split(s, " ")) <= 3 Then
            For Each w In Array("stok", "mevcut", "envanter", "bakiye", "inventory", "stock", "balance", "eldeki", "kalan")
                If InStr(" " & s, " " & w) > 0 Then OzStocky = True
            Next w
        End If
    Next c
    plainH = (n >= mPN * 0.5 And mPN <= 20)
    If plainH Then OzStocky = True
    If Not mPWs Is Nothing Then
        s = DzWords(mPWs.Name & " " & ActiveWorkbook.Name)
        If InStr(s, " stok") > 0 Or InStr(s, " stock") > 0 Or InStr(s, " envanter") > 0 Or InStr(s, " inventory") > 0 Or InStr(s, " bakiye") > 0 Then OzStocky = True
    End If
End Function

' A sütununun her değerinde B hep aynı mı? Tutan satır payı (tarayıcıdaki fd)
Private Function OzDep(ByVal a As Long, ByVal b As Long) As Double
    Dim va As Variant, vb As Variant, i As Long, ka As String, kb As String, m As Object, n As Long, bad As Long, ix As Long, vals() As String, k As Long
    va = OzCol(a)
    vb = OzCol(b)
    Set m = NewSet()
    ReDim vals(1 To oRows)
    For i = 1 To oRows
        ka = Trim$(Fold(OzKey(va(i))))
        kb = Trim$(Fold(OzKey(vb(i))))
        If Len(ka) > 0 And Len(kb) > 0 Then
            n = n + 1
            ix = IndexGet(m, ka)
            If ix = 0 Then
                k = k + 1
                vals(k) = kb
                IndexPut m, ka, k
            ElseIf vals(ix) <> kb Then
                bad = bad + 1
            End If
        End If
    Next i
    If n > 0 Then OzDep = 1 - bad / n
End Function

' Bütün değerler aynı basamak sayısındaysa o sayı, değilse 0
Private Function OzLenAll(ByVal c As Long) As Long
    Dim v As Variant, i As Long, L As Long, k As Long
    v = oNV(c)
    For i = 1 To oRows
        If Not IsEmpty(v(i)) Then
            k = Len(CStr(Abs(CDbl(v(i)))))
            If L = 0 Then
                L = k
            ElseIf k <> L Then
                Exit Function
            End If
        End If
    Next i
    OzLenAll = L
End Function

' Satır = önceki satır + başka bir sütun (banka bakiyesi). Dönen: o sütun, yoksa 0
Private Function OzChain(ByVal c As Long) As Long
    Dim v As Variant, w As Variant, t As Long, i As Long, pi As Long, m As Long, f As Long, b As Long, d As Double, tol As Double
    v = oNV(c)
    For t = 1 To mPN
        If t <> c And mPKind(t) = K_NUM And OzOk(t) Then
            w = oNV(t)
            m = 0
            f = 0
            b = 0
            pi = 0
            For i = 1 To oRows
                If Not IsEmpty(v(i)) Then
                    If pi > 0 Then
                        d = v(i) - v(pi)
                        tol = Abs(v(i)) * 0.000000001 + 0.011
                        m = m + 1
                        If Not IsEmpty(w(i)) Then
                            If Abs(d - w(i)) <= tol Then f = f + 1
                        End If
                        If Not IsEmpty(w(pi)) Then
                            If Abs(-d - w(pi)) <= tol Then b = b + 1
                        End If
                    End If
                    pi = i
                End If
            Next i
            If m >= 8 Then
                If f < b Then f = b
                If f / m >= 0.85 Then
                    OzChain = t
                    Exit Function
                End If
            End If
        End If
    Next t
End Function

' Aynı sayaçta ya da hesapta hep artıyor (endeks). Dosya bu sütuna göre sıralıysa sayılmaz. Dönen: o kırılım, yoksa 0
' ---------- Kanıt kuralı yardımcıları (tarayıcıdaki named, rateNamed, shape, shapeOk, idLike ile aynı) ----------
' Yer ve dönem adı ölçü kanıtı değildir: "count" öneki county ve country adlarını da tutar
Private Function OzNotMeas(ByVal c As Long) As Boolean
    Dim t As String, w As Variant
    t = " " & Trim$(DzWords(SplitCamel(mPNames(c)))) & " "
    For Each w In Array("county", "counties", "country", "countries", "counter")
        If InStr(t, " " & w & " ") > 0 Then OzNotMeas = True
    Next w
    If IsDimName(NameTokens(SplitCamel(mPNames(c)))) Then OzNotMeas = True
End Function

' Düzey bildiren ad (stok, bakiye): kalemler arasında toplanır, günler boyunca toplanmaz
Private Function OzLevelName(ByVal c As Long) As Boolean
    Dim t As String, w As Variant
    t = DzWords(SplitCamel(mPNames(c)))
    For Each w In Array("stok", "stock", "mevcut", "eldeki", "envanter", "inventory", "bakiye", "balance")
        If InStr(t, " " & w) > 0 Then OzLevelName = True
    Next w
End Function

' Adı toplanan bir ölçü diyor (aday sırası için; düzey adları dahil)
Private Function OzNamedRank(ByVal c As Long) As Boolean
    If OzNonAdd(c) Then Exit Function
    If OzNotMeas(c) Then Exit Function
    OzNamedRank = (IsMeasureName(NameTokens(SplitCamel(mPNames(c)))) Or OzMoney(c))
End Function

' Ad kanıtı: tarihli tabloda düzey adı tek başına emin kılmaz
Private Function OzNamedSum(ByVal c As Long) As Boolean
    If Not OzNamedRank(c) Then Exit Function
    If oDate > 0 And oProf <> "stok" Then
        If OzLevelName(c) Then Exit Function
    End If
    OzNamedSum = True
End Function

' Adı oran, fiyat ya da puan diyor (ortalama kanıtı)
Private Function OzRateNamed(ByVal c As Long) As Boolean
    Dim t As String, w As Variant
    t = DzWords(SplitCamel(mPNames(c))) & " "
    For Each w In Array("oran", "rate", "ratio", "yuzde", "percent", "puan", "skor", "score", "marj", "margin", "ortalama", "avg", "average", "mean", "sicaklik", "temp", "derece", "nps", "kidem", "tenure", "doluluk", "verim", "fiyat", "price", "maas", "salary", "kilo", "agirlik", "weight", "boy", "height")
        If InStr(t, " " & w) > 0 Then OzRateNamed = True
    Next w
    For Each w In Array("not", "notu", "grade", "csat", "memnuniyet", "ilerleme", "progress", "tamamlanma", "oee", "bounce")
        If InStr(t, " " & w & " ") > 0 Then OzRateNamed = True
    Next w
End Function

' Tutar ve adet gibi dağılıyor: eksiye inmiyor, çoğu satırda küçük, birkaç satırda çok büyük (ortalama medyanın belirgin üstünde)
Private Function OzShape(ByVal c As Long) As Boolean
    Dim v As Variant, a() As Double, n As Long, i As Long, stp As Long, med As Double
    If c < 1 Or c > mPN Then Exit Function
    If oShp(c) > 0 Then
        OzShape = (oShp(c) = 1)
        Exit Function
    End If
    oShp(c) = 2
    If Not OzOk(c) Then Exit Function
    If oSt(c, 1) < 20 Or oSt(c, 4) < 0 Or oSt(c, 9) < 0.6 Or oSt(c, 3) <= 0 Then Exit Function
    v = oNV(c)
    stp = oRows \ 2000
    If stp < 1 Then stp = 1
    ReDim a(1 To oRows \ stp + 1)
    For i = 1 To oRows Step stp
        If Not IsEmpty(v(i)) Then
            n = n + 1
            a(n) = v(i)
        End If
    Next i
    If n = 0 Then Exit Function
    med = OzMedian(a, n)
    If oSt(c, 3) >= Abs(med) * 1.25 Then oShp(c) = 1
    OzShape = (oShp(c) = 1)
End Function

Private Function OzShapeOk(ByVal c As Long) As Boolean
    If oNa(c) Then Exit Function
    If OzNotMeas(c) Then Exit Function
    If oSt(c, 6) >= 0.95 And mPUniq(c) > oSt(c, 1) * 0.5 Then Exit Function
    OzShapeOk = OzShape(c)
End Function

' Çoğu satırda ayrı değer alan, adı bir şey söylemeyen tam sayı: numara gibi
Private Function OzIdLike(ByVal c As Long) As Boolean
    If Not OzOk(c) Then Exit Function
    If OzNamedSum(c) Or OzNonAdd(c) Or OzRate(c) Then Exit Function
    If oSt(c, 6) < 0.95 Or oSt(c, 1) < 20 Or mPUniq(c) <= oSt(c, 1) * 0.9 Then Exit Function
    OzIdLike = Not OzShape(c)
End Function

' Adı enlem ya da boylam diyor
Private Function OzGeoName(ByVal c As Long) As Boolean
    Dim t As String, w As Variant
    t = " " & Trim$(DzWords(SplitCamel(mPNames(c)))) & " "
    For Each w In Array("lat", "latitude", "enlem", "lon", "long", "lng", "longitude", "boylam")
        If InStr(t, " " & w & " ") > 0 Then OzGeoName = True
    Next w
End Function

' Değerler lim aralığında ve çoğu kesirli mi (koordinat adayı)
Private Function OzCoordLike(ByVal c As Long, ByVal lim As Double) As Boolean
    If Not OzOk(c) Then Exit Function
    If oSt(c, 1) < 8 Then Exit Function
    If oSt(c, 4) < -lim Or oSt(c, 5) > lim Then Exit Function
    OzCoordLike = (oSt(c, 6) <= 0.3)
End Function

' Birikimli: satırlar tarihe göre sıralıyken hiç azalmıyor (dönüş -1) ya da her birimin kendi içinde hiç azalmıyor (dönüş: birim sütunu)
Private Function OzCumGroup(ByVal c As Long, ByVal hint As Boolean) As Long
    Dim v As Variant, dv As Variant, d As Long, bd As Long, i As Long, n As Long, m As Long, up As Long, st As Long, pp As Double, hasP As Boolean, x As Double
    Dim e As Long, kv As Variant, st2 As Object, ix As Long, last() As Double, k As Long, key As String, lim As Double, tried As Long, best As Long, usedE() As Boolean, thr As Double
    Dim gS As Boolean, nb As Long, db As Long, pk As Long, pv As Double, skipE As Boolean
    If oSt(c, 4) < 0 Then Exit Function
    v = oNV(c)
    n = oSt(c, 1)
    ' Tarihe göre sıralı mı (artan)?
    For d = 1 To mPN
        If mPKind(d) = K_DATE And mPUniq(d) > 1 Then
            If bd = 0 Then
                bd = d
            ElseIf mPUniq(d) > mPUniq(bd) Then
                bd = d
            End If
        End If
    Next d
    ' Her tarihte tek satır olmalı: aynı ayda üç bölge yazan, düzenli büyüyen satış tablosu da "hiç azalmıyor" görünür
    If bd > 0 Then
        If mPUniq(bd) < n * 0.9 Then bd = 0
    End If
    If bd > 0 And n >= 20 Then
        dv = OzCol(bd)
        hasP = False
        For i = 1 To oRows
            If IsDate(dv(i)) Or IsNumeric(dv(i)) Then
                If Not IsEmpty(dv(i)) Then
                    x = CDbl(dv(i))
                    If hasP Then
                        m = m + 1
                        If x >= pp Then up = up + 1
                    End If
                    pp = x
                    hasP = True
                End If
            End If
        Next i
        If m >= 8 Then
            If up / m >= 0.98 Then
                m = 0
                up = 0
                st = 0
                hasP = False
                For i = 1 To oRows
                    If Not IsEmpty(v(i)) Then
                        If hasP Then
                            m = m + 1
                            If v(i) >= pp Then up = up + 1
                            If v(i) > pp Then st = st + 1
                        End If
                        pp = v(i)
                        hasP = True
                    End If
                Next i
                If hint Then thr = 0.985 Else thr = 0.97
                If m >= 19 Then
                    If up / m >= thr And st / m >= 0.5 Then
                        OzCumGroup = -1
                        Exit Function
                    End If
                End If
            End If
        End If
    End If
    If n < 40 Then Exit Function
    ' Dosya bu sütuna göre sıralıysa her kırılımda da artar; birikimli sayılmaz
    m = 0
    up = 0
    hasP = False
    For i = 1 To oRows
        If Not IsEmpty(v(i)) Then
            If hasP Then
                m = m + 1
                If v(i) >= pp Then up = up + 1
            End If
            pp = v(i)
            hasP = True
        End If
    Next i
    gS = False
    If m > 0 Then
        If up / m >= 0.98 Then gS = True
    End If
    lim = n * 0.5
    If lim < 30 Then lim = 30
    ReDim usedE(1 To mPN)
    For tried = 1 To 4
        ' Birim adayları: en çok değerli olandan başlayarak dört sütun
        best = 0
        For e = 1 To mPN
            If e <> c And Not usedE(e) And (mPKind(e) = K_CAT Or mPKind(e) = K_ID Or mPKind(e) = K_TEXT) And mPUniq(e) >= 2 And mPUniq(e) <= n / 5 Then
                If best = 0 Then
                    best = e
                ElseIf mPUniq(e) > mPUniq(best) Then
                    best = e
                End If
            End If
        Next e
        If best = 0 Then Exit Function
        usedE(best) = True
        kv = OzCol(best)
        Set st2 = NewSet()
        ReDim last(1 To oRows)
        k = 0
        m = 0
        up = 0
        st = 0
        nb = 0
        db = 0
        pk = 0
        For i = 1 To oRows
            If Not IsEmpty(v(i)) Then
                key = Trim$(Fold(OzKey(kv(i))))
                If Len(key) > 0 Then
                    ix = IndexGet(st2, key)
                    If ix = 0 Then
                        k = k + 1
                        IndexPut st2, key, k
                        ix = k
                    Else
                        m = m + 1
                        If v(i) >= last(ix) Then up = up + 1
                        If v(i) > last(ix) Then st = st + 1
                    End If
                    last(ix) = v(i)
                    If pk > 0 And ix <> pk Then
                        nb = nb + 1
                        If v(i) < pv Then db = db + 1
                    End If
                    pk = ix
                    pv = v(i)
                End If
            End If
        Next i
        ' Sıralı dosya: birim değişirken de düşmüyorsa sütun sıra numarasıdır; alt alta dizilmiş birikimli sayı her birimde baştan başlar
        skipE = False
        If gS Then
            If nb = 0 Then
                skipE = True
            ElseIf db / nb < 0.3 Then
                skipE = True
            End If
        End If
        If m >= lim And Not skipE Then
            If hint Then thr = 0.995 Else thr = 0.97
            If up / m >= thr And st / m >= 0.4 Then
                OzCumGroup = best
                Exit Function
            End If
            If hint Then thr = 0.997 Else thr = 0.985
            If m >= 200 And up / m >= thr And st / m >= 0.1 Then
                OzCumGroup = best
                Exit Function
            End If
        End If
    Next tried
End Function

Private Function OzRising(ByVal c As Long) As Long
    Dim v As Variant, e As Long, kv As Variant, i As Long, gu As Long, gm As Long, pp As Double, hasP As Boolean, n As Long
    Dim m As Object, ix As Long, last() As Double, k As Long, cnt As Long, up As Long, st As Long, key As String, lim As Double
    v = oNV(c)
    n = oSt(c, 1)
    For i = 1 To oRows
        If Not IsEmpty(v(i)) Then
            If hasP Then
                gm = gm + 1
                If v(i) >= pp Then gu = gu + 1
            End If
            pp = v(i)
            hasP = True
        End If
    Next i
    If gm = 0 Then Exit Function
    If gu / gm >= 0.9 Or gu / gm <= 0.1 Then Exit Function
    lim = n * 0.5
    If lim < 8 Then lim = 8
    For e = 1 To mPN
        If e <> c And (mPKind(e) = K_CAT Or mPKind(e) = K_ID) And mPUniq(e) >= 2 And mPUniq(e) <= n / 3 Then
            kv = OzCol(e)
            Set m = NewSet()
            ReDim last(1 To oRows)
            k = 0
            cnt = 0
            up = 0
            st = 0
            For i = 1 To oRows
                If Not IsEmpty(v(i)) Then
                    key = Trim$(Fold(OzKey(kv(i))))
                    If Len(key) > 0 Then
                        ix = IndexGet(m, key)
                        If ix = 0 Then
                            k = k + 1
                            IndexPut m, key, k
                            ix = k
                        Else
                            cnt = cnt + 1
                            If v(i) >= last(ix) Then up = up + 1
                            If v(i) > last(ix) Then st = st + 1
                        End If
                        last(ix) = v(i)
                    End If
                End If
            Next i
            If cnt >= lim Then
                If up / cnt >= 0.98 And st / cnt >= 0.8 Then
                    OzRising = e
                    Exit Function
                End If
            End If
        End If
    Next e
End Function

' ---------- Sayının anlamı: "bu sayı toplanır mı?" (tarayıcıdaki data.js > meaningPass ile aynı kurallar) ----------
' Sütunlar birbirine bakılarak sınanır. Başlık yalnız veto eder (adı açıkça ölçü diyen sütun numara sayılmaz); kararı değer verir.
' Kararlar önce toplanır, sonra uygulanır: bir sütunun türü değişince ötekinin sınaması etkilenmesin (tarayıcıdaki gibi).
Private Sub OzMeaning()
    Dim c As Long, d As Long, n As Long, u As Long, mn As Double, mx As Double, ints As Boolean, hint As Boolean, toks As Variant
    Dim dec() As Long, why() As String, done As Boolean, L As Long, t As Long, sp As Boolean, txt As String
    If oRows < 8 Then Exit Sub
    If Not mPWs Is Nothing Then
        If InStr(mPWs.Name, T2(" (düz)", " (tidy)")) > 0 Then Exit Sub
    End If
    ReDim dec(1 To mPN)
    ReDim why(1 To mPN)
    For c = 1 To mPN
        If mPKind(c) = K_NUM And mPUniq(c) > 1 And OzOk(c) Then
            n = oSt(c, 1)
            If n >= 8 Then
                mn = oSt(c, 4)
                mx = oSt(c, 5)
                ints = (oSt(c, 6) >= 1)
                u = mPUniq(c)
                toks = NameTokens(SplitCamel(mPNames(c)))
                hint = IsMeasureName(toks)
                done = False
                ' 0a. Koordinat: adı enlem ya da boylam diyen sütun ve yanındaki eşi (tarayıcıdaki gibi yalnız komşu sütuna bakılır)
                If Not ints And Not hint Then
                    For d = c - 1 To c + 1 Step 2
                        If Not done And d >= 1 And d <= mPN Then
                            If mPKind(d) = K_NUM And OzOk(d) Then
                                If (OzCoordLike(c, 90) And OzCoordLike(d, 180)) Or (OzCoordLike(c, 180) And OzCoordLike(d, 90)) Then
                                    If OzGeoName(c) Or OzGeoName(d) Then
                                        dec(c) = 6
                                        why(c) = T2(mPNames(d) & " ile birlikte koordinat gibi duruyor (enlem ve boylam); toplanmadı", "together with " & mPNames(d) & " it looks like coordinates (latitude and longitude); not summed")
                                        done = True
                                    End If
                                End If
                            End If
                        End If
                    Next d
                End If
                If Not done And ints And Not hint And u >= 3 And u <= n * 0.5 Then
                    ' 1. Kimlik: tekrar eden tam sayı, bir metin sütunuyla birebir eşleşiyor
                    For d = 1 To mPN
                        If Not done And (mPKind(d) = K_CAT Or mPKind(d) = K_TEXT) And mPUniq(d) > 1 And mPUniq(d) >= u * 0.8 And mPUniq(d) <= u * 1.25 Then
                            If OzDep(c, d) >= 0.97 Then
                                If OzDep(d, c) >= 0.8 Then
                                    dec(c) = 1
                                    why(c) = T2("her değeri tek bir " & mPNames(d) & " değerine karşılık geliyor; numara sayıldı, toplanmadı", "each value maps to a single " & mPNames(d) & "; read as a code, not summed")
                                    done = True
                                End If
                            End If
                        End If
                    Next d
                    ' 2. Kod: tekrar eden, aralıklı tam sayı
                    If Not done Then
                        L = OzLenAll(c)
                        sp = ((mx - mn + 1) >= 20 * u)
                        If L >= 5 And u < n And sp Then
                            dec(c) = 1
                            done = True
                        ElseIf mn >= 100 And sp And n >= 5 * u Then
                            If L > 0 Then
                                dec(c) = 1
                            ElseIf u <= 12 Then
                                dec(c) = 2
                            Else
                                dec(c) = 4
                            End If
                            done = True
                        End If
                        If done Then
                            If dec(c) = 1 Then
                                why(c) = T2("hep aynı uzunlukta, tekrar eden ve aralıklı numara; kod sayıldı, toplanmadı", "same-length, repeating, widely spaced numbers; read as a code, not summed")
                            ElseIf dec(c) = 2 Then
                                why(c) = T2("az sayıda, tekrar eden ve aralıklı numara; kırılım sayıldı, toplanmadı", "a few repeating, widely spaced numbers; read as a category, not summed")
                            Else
                                why(c) = T2("tekrar eden ve aralıklı numara; toplanmadı", "repeating, widely spaced numbers; not summed")
                            End If
                        End If
                    End If
                End If
                ' 3. Yıl
                If Not done And ints And Not hint And mn >= 1900 And mx <= 2100 And u >= 2 Then
                    dec(c) = 2
                    why(c) = T2("değerler yıl gibi duruyor; kırılım sayıldı, toplanmadı", "values look like years; read as a category, not summed")
                    done = True
                End If
                ' 4. Birikimli: satır = önceki satır + başka sütun
                If Not done Then
                    t = OzChain(c)
                    If t > 0 Then
                        dec(c) = 5
                        why(c) = T2("her satır bir öncekine " & mPNames(t) & " eklenerek oluşuyor; birikimli sayıldı, toplanmadı", "each row is the previous one plus " & mPNames(t) & "; read as a running balance, not summed")
                        done = True
                    End If
                End If
                ' 4a/4c. Birikimli: tarihle birlikte ya da her birimin kendi içinde hiç azalmıyor
                If Not done Then
                    t = OzCumGroup(c, hint)
                    If t = -1 Then
                        dec(c) = 5
                        why(c) = T2("tarih ilerledikçe hiç azalmıyor; birikimli sayıldı, toplanmadı", "never falls as the date advances; read as a running total, not summed")
                        done = True
                    ElseIf t > 0 Then
                        dec(c) = 5
                        why(c) = T2("her " & mPNames(t) & " için hiç azalmıyor; birikimli sayıldı, toplanmadı", "never falls within each " & mPNames(t) & "; read as a cumulative figure, not summed")
                        done = True
                    End If
                End If
                ' 4b. Birikimli: aynı sayaçta hep artıyor
                If Not done And u >= n * 0.5 Then
                    t = OzRising(c)
                    If t > 0 Then
                        dec(c) = 5
                        why(c) = T2("her " & mPNames(t) & " için hep artıyor; birikimli (endeks) sayıldı, toplanmadı", "always rising within each " & mPNames(t) & "; read as a cumulative reading, not summed")
                        done = True
                    End If
                End If
                ' 5. Kırılımın özelliği: bir kırılımın her değerinde hep aynı sayı
                If Not done Then
                    For d = 1 To mPN
                        If Not done And mPKind(d) = K_CAT And mPUniq(d) >= 2 And mPUniq(d) <= 50 And u <= mPUniq(d) And n >= 5 * mPUniq(d) Then
                            If OzDep(d, c) >= 0.995 Then
                                dec(c) = 3
                                why(c) = T2("her " & mPNames(d) & " değerinde hep aynı; o kırılımın özelliği sayıldı, toplanmadı", "constant within each " & mPNames(d) & "; read as an attribute, not summed")
                                done = True
                            End If
                        End If
                    Next d
                End If
                ' 6. Puan ölçeği: 0-10 arası tam sayılar, adı adet demiyor
                If Not done And ints And mn >= 0 And mx <= 10 And u >= 3 And n >= 30 Then
                    If Not TokenHit(toks, "", "adet aded miktar qty quant palet koli pallet carton sayi count gun day saat hour") Then
                        dec(c) = 4
                        why(c) = T2("0-10 arası puan gibi duruyor; ortalaması alındı", "looks like a 0-10 score; averaged")
                    End If
                End If
            End If
        End If
    Next c
    For c = 1 To mPN
        Select Case dec(c)
            Case 1: mPKind(c) = K_ID
            Case 2: mPKind(c) = K_CAT
            Case 3: oNa(c) = True
            Case 4
                oNa(c) = True
                oUns(c) = True
            Case 5
                oNa(c) = True
                oCum(c) = True
            Case 6
                oNa(c) = True
                oGeo(c) = True
        End Select
        If dec(c) > 0 Then
            If Len(txt) > 0 Then txt = txt & " "
            txt = txt & mPNames(c) & ": " & why(c) & "."
        End If
    Next c
    ' Roller yeniden okununca (soru ya da düzeltme sonrası) türü değişmiş sütunlar yeniden sınanmaz; not kaybolmasın
    If Len(txt) > 0 Then oSemNote = txt
End Sub

' Sütun adına göre hatırlama (tarayıcıdaki ozColMem): kullanıcı bir sütunu ana sayı seçince adı ve hesap türü saklanır
Private Function OzColMem(ByVal c As Long) As String
    Dim v As String
    If c < 1 Then Exit Function
    v = OzRegGet("sutun." & Trim$(Fold(mPNames(c))))
    If v = "sum" Or v = "mean" Then OzColMem = v
End Function

Private Sub OzColLearn(ByVal c As Long, ByVal agg As String)
    If c < 1 Then Exit Sub
    If agg <> "sum" And agg <> "mean" Then Exit Sub
    OzRegSet "sutun." & Trim$(Fold(mPNames(c))), agg
End Sub

Private Sub OzRoles(ByVal keepProf As String)
    Dim c As Long, i As Long, j As Long, k As Long, d As Long, a As Long, b As Long, t As Long, q As Long, ser As Long, ent As Boolean, evLog As Boolean
    Dim x As Double, y As Double, z As Double, n As Long, ok As Long, best As Double, sc As Double, per As Double, r As Double, f As Double, mr As Double
    Dim past() As Long, nPast As Long, plan As Long, act As Long, prQ As Long, prP As Long, prV As Long, thT As Long, thQ As Long
    Dim meas() As Long, nM As Long, pm() As Long, nPm As Long, va As Variant, vb As Variant, vc As Variant, tc() As Long, nT As Long
    Dim cand As Long, bestC As Long, used As String, sel(1 To 4) As Long, sco() As Double
    Dim srt() As Double, kid() As Boolean, tdy As Boolean, stky As Boolean, plainH As Boolean
    Dim knownAgg As String, hintM As Boolean, movesM As Boolean, rMin As Double, nOth As Long
    Dim xOk As Boolean, rkC As Long, rkM As Long, aloneM As Boolean, planNm As Boolean, ser1 As Boolean, dvS As Variant, nD As Long, uD As Object, keyD As String
    OzPrep
    DnFindCur
    oNotes = ""
    OzMeaning
    If Len(oSemNote) > 0 Then OzNoteAdd oSemNote
    oKnown = False
    oConfWhy = ""
    oTplName = ""
    oTplInfo = ""
    oMax = 0
    oLow = False
    oNR = 0
    oNX = 0
    oND = 0
    ' İleri tarih
    oExp = 0
    best = 0
    ' Yan yana dönemlerden çevrilen tabloda tarih dönemdir; ileri tarih ya da stok görüntüsü sayılmaz
    If Not mPWs Is Nothing Then tdy = (InStr(mPWs.Name, T2(" (düz)", " (tidy)")) > 0)
    stky = OzStocky(plainH)
    For c = 1 To mPN
        If mPKind(c) = K_DATE And OzOk(c) And Not OzBirth(c) Then
            If tdy Then sc = 0 Else sc = OzFut(c)
            If sc >= 0.25 And sc > best Then
                best = sc
                oExp = c
            End If
        End If
    Next c
    ' Geçmiş tarihler: farklı değeri çok olan önce
    ReDim past(1 To mPN)
    ReDim srt(1 To mPN)
    For c = 1 To mPN
        If mPKind(c) = K_DATE And c <> oExp And mPUniq(c) > 1 And Not OzBirth(c) Then
            srt(c) = OzSorted(c)
            nPast = nPast + 1
            past(nPast) = c
        End If
    Next c
    For i = 1 To nPast - 1
        For j = i + 1 To nPast
            If srt(past(j)) > srt(past(i)) Or (srt(past(j)) = srt(past(i)) And mPUniq(past(j)) > mPUniq(past(i))) Then
                t = past(i)
                past(i) = past(j)
                past(j) = t
            End If
        Next j
    Next i
    ' Dönemli anlık kayıt: az tarih, her tarihte aynı kalemler
    oItem = 0
    ser = 0
    For k = 1 To nPast
        d = past(k)
        If mPUniq(d) >= 2 And mPUniq(d) <= 60 And ((Not tdy And stky) Or keepProf = "stok") Then
            per = oRows / mPUniq(d)
            For c = 1 To mPN
                If ser = 0 And OzIsDim(c) Then
                    If mPUniq(c) >= 10 And mPUniq(c) >= per * 0.8 And mPUniq(c) <= per * 1.25 Then
                        If OzSnap(d, c) Then
                            ser = d
                            oItem = c
                        End If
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
                ElseIf mPUniq(c) > mPUniq(oItem) Or (mPUniq(c) = mPUniq(oItem) And mPKind(oItem) = K_ID And mPKind(c) <> K_ID) Then
                    oItem = c
                End If
            End If
        Next c
    End If
    If ser = 0 And oItem > 0 Then ent = (mPUniq(oItem) >= oRows * 0.9)
    ' Ölçüler (oran gibi duranlar hariç)
    ReDim meas(1 To mPN)
    For c = 1 To mPN
        If mPKind(c) = K_NUM And mPUniq(c) > 1 And OzOk(c) Then
            If Not OzRate(c) Then
                nM = nM + 1
                meas(nM) = c
            End If
        End If
    Next c
    ' Plan çifti: çok güçlü ilişki, toplamları yakın, biri belirgin daha yuvarlak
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
    ' Adı açıkça plan/hedef olan sütun, düz (her ay aynı) bir plan olsa da toplamı yakınsa plandır (tarayıcıyla aynı)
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
    ' Çarpım: bir sütun diğer ikisinin çarpımı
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
    ' Eşik: az farklı değerli bir sütun; bir ölçü onun altında kalabiliyor
    ReDim tc(1 To mPN)
    For c = 1 To mPN
        If mPKind(c) = K_NUM And mPUniq(c) > 1 And mPUniq(c) <= 12 And c <> plan And OzOk(c) And (plainH Or OzSaid(c, 1)) Then
            ' Eşik tam sayıdır; kesirli az değerli sütun (birim fiyat gibi) eşik sayılmaz
            If oSt(c, 4) >= 0 And oSt(c, 6) >= 0.95 Then
                nT = nT + 1
                tc(nT) = c
            End If
        End If
    Next c
    For c = 1 To mPN
        If mPKind(c) = K_CAT And mPUniq(c) > 1 And mPUniq(c) <= 12 And OzOk(c) And (plainH Or OzSaid(c, 1)) Then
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
    ' Olay tarihi ya da kayıt tarihi
    oDate = 0
    oMove = 0
    If ser > 0 Then
        oDate = ser
    ElseIf nPast > 0 Then
        d = past(1)
        ' Olay günlüğü: tarih aralığındaki günlerin çoğunda kayıt varsa (satış, işlem, gönderi) olay tarihidir
        If ent And oExp = 0 Then
            evLog = (OzCover(d) >= 0.6)
            ' Sıra numarası ve tarihi birlikte artan tablo da olay günlüğüdür
            If Not evLog And srt(d) > 0 And mPKind(oItem) = K_ID Then evLog = (OzSorted(oItem) > 0)
        End If
        If ent And Not evLog And (mPUniq(d) / oRows > 0.8 Or oExp > 0 Or thT > 0 Or prV > 0 Or nPast >= 2) Then
            oMove = d
        Else
            oDate = d
        End If
    End If
    oSeries = (ser > 0)
    ' Veri türü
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
    ' Ana ölçü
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
                    If c <> plan And c <> thT And Not oGeo(c) Then
                        If k = 2 Or oProf <> "stok" Or oSt(c, 6) >= 0.95 Then
                            ' Sıra: süre ve oranlar sonda; adı ölçü diyen, sonra tutar gibi dağılan, sonra toplamı büyük olan
                            If oMain = 0 Then
                                oMain = c
                            ElseIf OzLate(c) < OzLate(oMain) Then
                                oMain = c
                            ElseIf OzLate(c) = OzLate(oMain) Then
                                rkC = IIf(OzNamedRank(c), 2, IIf(OzShapeOk(c), 1, 0))
                                rkM = IIf(OzNamedRank(oMain), 2, IIf(OzShapeOk(oMain), 1, 0))
                                If rkC > rkM Or (rkC = rkM And Abs(oSt(c, 2)) > Abs(oSt(oMain, 2))) Then oMain = c
                            End If
                        End If
                    End If
                Next i
            End If
        Next k
        If oMain = 0 Then
            For c = 1 To mPN
                If oMain = 0 And mPKind(c) = K_NUM And mPUniq(c) > 1 Then
                    If OzOk(c) Then
                        oMain = c
                    Else
                        OzNoteAdd mPNames(c) & T2(": bütün sayılar metin olarak yazılmış, toplanamadı.", ": every number is stored as text, so it could not be summed.")
                    End If
                End If
            Next c
            ' Her satırda aynı tutar (sabit kira, aidat): başka sayı sütunu yoksa adı ölçü diyen sabit sütun raporun sayısıdır (web ile aynı)
            aloneM = (oMain = 0)
            For c = 1 To mPN
                If mPKind(c) = K_NUM And mPUniq(c) > 1 Then aloneM = False
            Next c
            For c = 1 To mPN
                If aloneM And oMain = 0 And mPKind(c) = K_NUM And mPUniq(c) = 1 Then
                    If OzOk(c) And Not oGeo(c) And Not oNa(c) Then
                        If oSt(c, 2) <> 0 And OzNamedSum(c) Then oMain = c
                    End If
                End If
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
        ' Birim: miktar tam sayı, başka bir ölçü kesirli ve pozitifse değer = miktar × birim
        If oVal = 0 And oQty > 0 Then
            If oSt(oQty, 6) >= 0.95 And (plainH Or OzSaid(oQty, 2)) Then
                For i = 1 To nM
                    c = meas(i)
                    If oPrice = 0 And c <> oQty And c <> thT And c <> plan Then
                        If oSt(c, 4) > 0 And oSt(c, 6) < 0.5 And (plainH Or OzSaid(c, 3)) Then oPrice = c
                    End If
                Next i
                If oPrice > 0 Then OzNoteAdd mPNames(oQty) & " tam sayı, " & mPNames(oPrice) & " kesirli: " & mPNames(oPrice) & " birim değer sayıldı (değer = " & mPNames(oQty) & " × " & mPNames(oPrice) & ")."
            End If
        End If
        If oVal > 0 Then oMain = oVal
    End If
    ' Kullanıcının daha önce (başka tabloda ya da dosyada) ana sayı seçtiği adı taşıyan sütun varsa o alınır, sorulmaz
    knownAgg = ""
    If oForceCount Then
        oMain = 0
    ElseIf oProf <> "stok" And Not tdy And Not oInd Then
        bestC = 0
        If oMain > 0 Then
            If Len(OzColMem(oMain)) > 0 Then bestC = oMain
        End If
        If bestC = 0 Then
            For i = 1 To nM
                c = meas(i)
                If c <> plan And c <> thT Then
                    If Len(OzColMem(c)) > 0 Then
                        If bestC = 0 Then
                            bestC = c
                        ElseIf Abs(oSt(c, 2)) > Abs(oSt(bestC, 2)) Then
                            bestC = c
                        End If
                    End If
                End If
            Next i
        End If
        If bestC > 0 Then
            oMain = bestC
            knownAgg = OzColMem(bestC)
            oKnown = True
        End If
    End If
    oTgt = 0
    If oMain > 0 And plan > 0 And act = oMain Then oTgt = plan
    If oMain = 0 Then
        oAgg = "count"
    ElseIf Len(knownAgg) > 0 Then
        oAgg = knownAgg
    Else
        oAgg = OzAggOf(oMain)
    End If
    ' Ana sayıdan emin miyiz? (tarayıcıdaki conf, 26 Aralık 2026) Emin olmak için kanıt gerekir: adı toplanan ölçü diyor, çarpım ya da plan
    ' ilişkisi var, dosyadaki tek tutar benzeri sütun o, ya da tablo düz bir zaman serisi. Kanıt yoksa özet kurulmadan önce sorulur.
    oConfBy = ""
    hintM = False
    If oMain > 0 Then hintM = OzNamedSum(oMain)
    If oMain > 0 And Not oKnown And Not tdy And Not oInd And (oProf <> "stok" Or (Not oSeries And prV = 0 And Not hintM)) Then
        nOth = 0
        aloneM = True
        For c = 1 To mPN
            If c <> oMain And c <> plan And mPKind(c) = K_NUM And mPUniq(c) > 1 And OzOk(c) Then
                If Not oGeo(c) Then
                    If Not OzNonAdd(c) And Not OzRate(c) Then nOth = nOth + 1
                    If Not oNa(c) And Not OzRateNamed(c) And InStr(DzWords(SplitCamel(mPNames(c))) & " ", " yas ") = 0 And InStr(DzWords(SplitCamel(mPNames(c))) & " ", " age ") = 0 Then
                        If Not OzIdLike(c) Then aloneM = False
                    End If
                End If
            End If
        Next c
        planNm = False
        If plan > 0 Then
            If InStr(DzWords(SplitCamel(mPNames(plan))), " plan") > 0 Or InStr(DzWords(SplitCamel(mPNames(plan))), " hedef") > 0 Or InStr(DzWords(SplitCamel(mPNames(plan))), " butce") > 0 Or InStr(DzWords(SplitCamel(mPNames(plan))), " target") > 0 Or InStr(DzWords(SplitCamel(mPNames(plan))), " budget") > 0 Then planNm = True
        End If
        ' Düz zaman serisi: salt sayı tablosu, her satır ayrı bir tarih (dönemin değeri satırın kendisidir)
        ser1 = False
        If oProf = "zaman" And oDate > 0 And Not oNa(oMain) Then
            If Not OzNotMeas(oMain) And Not OzIdLike(oMain) Then
                ser1 = True
                For c = 1 To mPN
                    If (mPKind(c) = K_CAT Or mPKind(c) = K_TEXT) And mPUniq(c) > 1 Then ser1 = False
                Next c
                If ser1 And oSt(oMain, 6) >= 0.95 And mPUniq(oMain) = oSt(oMain, 1) And oSt(oMain, 5) - oSt(oMain, 4) + 1 = oSt(oMain, 1) Then ser1 = False
                If ser1 Then
                    dvS = OzCol(oDate)
                    nD = 0
                    rkC = 0
                    Set uD = NewSet()
                    For i = 1 To oRows
                        If Not IsEmpty(dvS(i)) Then
                            nD = nD + 1
                            keyD = CStr(dvS(i))
                            If IndexGet(uD, keyD) = 0 Then
                                IndexPut uD, keyD, nD
                                rkC = rkC + 1
                            End If
                        End If
                    Next i
                    If nD < 8 Or nD < oRows * 0.98 Or rkC <> nD Then ser1 = False
                End If
            End If
        End If
        If oAgg <> "sum" Then
            If OzRateNamed(oMain) Then
                oConfBy = "rate"
            ElseIf ser1 Then
                oConfBy = "series"
            End If
        ElseIf oNa(oMain) Then
        ElseIf hintM Then
            oConfBy = "named"
        ElseIf prV > 0 And prV = oMain Then
            oConfBy = "product"
        ElseIf plan > 0 And act = oMain And (planNm Or OzShapeOk(oMain)) Then
            oConfBy = "plan"
        ElseIf aloneM And OzShapeOk(oMain) Then
            oConfBy = "single"
        ElseIf ser1 Then
            oConfBy = "series"
        End If
        If oUns(oMain) Then
            oConfWhy = "unsure"
        ElseIf Len(oConfBy) = 0 Then
            If oNa(oMain) Or oAgg = "mean" Then
                oConfWhy = "meas"
            ElseIf oSt(oMain, 6) >= 0.95 Then
                oConfWhy = "int"
            ElseIf nOth > 0 Then
                oConfWhy = "many"
            ElseIf oRows < 30 Then
                oConfWhy = "small"
            Else
                oConfWhy = "meas"
            End If
        End If
        ' Her dönemde tek satır varsa "ortalaması" demek yanıltır: dönemin değeri odur
        If oConfBy = "series" And Len(knownAgg) = 0 Then oAgg = "sum"
        ' Süre: toplanır mı (duruş) ortalaması mı alınır (bekleme), sayı söylemez
        If Len(oConfWhy) = 0 And oAgg = "sum" And prV = 0 Then
            If OzLate(oMain) = 1 Then oConfWhy = "sure"
        End If
    End If
    ' Alt oran: küçük bir sayım ana ölçüyle birlikte artıyorsa
    If oMain > 0 And oAgg = "sum" Then
        ' Para tutarı kuruşlu olur; tam sayı koşulu yalnız iki sayımın oranında aranır. Birim fiyat sütunu varsa kartı zaten var.
        If (oSt(oMain, 6) >= 0.95 Or (OzMoney(oMain) And oPrice = 0)) And oSt(oMain, 2) <> 0 Then
            For i = 1 To nM
                a = meas(i)
                If oNR = 0 And a <> oMain And a <> plan And a <> thT Then
                    If oSt(a, 6) >= 0.95 And Not OzNonAdd(a) And (oSt(oMain, 6) >= 0.95 Or Not OzMoney(a)) Then
                        f = oSt(a, 2) / oSt(oMain, 2)
                        If oSt(a, 3) > 0.000000001 Then mr = oSt(oMain, 3) / oSt(a, 3) Else mr = oSt(oMain, 3) / 0.000000001
                        If f > 0 And f < 0.3 And mr <= 1000 Then
                            If OzCorr(a, oMain, r) Then
                                If r >= 0.3 Then
                                    oNR = 1
                                    oRSm = a
                                    If OzMoney(oMain) And Not OzMoney(a) Then
                                        oRLab(1) = mPNames(oMain) & " / " & mPNames(a)
                                        oRNum(1) = oMain
                                        oRDen(1) = a
                                        oRPct(1) = False
                                    Else
                                        oRLab(1) = mPNames(a) & " / " & mPNames(oMain)
                                        oRNum(1) = a
                                        oRDen(1) = oMain
                                        oRPct(1) = True
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            Next i
        End If
    End If
    ' Kırılımlar: ana ölçüyü en iyi açıklayanlar önce
    ReDim sco(1 To mPN)
    For c = 1 To mPN
        sco(c) = -1E+300
        If OzIsDim(c) And c <> oItem And mPKind(c) <> K_ID And mPUniq(c) >= 2 And mPUniq(c) <= 200 And c <> thT And c <> oCur Then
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
    ' Alt kırılım sona: değeri başka bir kırılımı belirleyen (her ürün kodu tek kategoride, her mağaza tek bölgede)
    ' ve ondan çok değerli sütun, üst kırılımın arkasına gider. Yönetici önce bölge ve kategoriyle düşünür (tarayıcıdaki gibi).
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
    ' Ek ölçüler: kullanılmayanlar, oran gibi duranlar sonda, büyükten küçüğe
    used = "," & oMain & "," & oTgt & "," & oQty & "," & oVal & "," & thT & "," & plan & ","
    If oNR > 0 Then used = used & oRSm & ","
    For k = 1 To 2
        bestC = 0
        For c = 1 To mPN
            ' Koordinat ve numara benzeri tam sayı yan kart olmaz (tarayıcıdaki idLike)
            xOk = False
            If mPKind(c) = K_NUM And mPUniq(c) > 1 And OzOk(c) And InStr(used, "," & c & ",") = 0 Then
                If Not oGeo(c) Then xOk = Not OzIdLike(c)
            End If
            If xOk Then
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
        ' Adı toplanan ölçü demeyen sütunun toplamı yazılmaz, ortalaması yazılır (çarpımın miktarı ve değeri dışında)
        If Not OzNamedSum(bestC) And Not (prV > 0 And (bestC = prQ Or bestC = prV)) Then oXAgg(oNX) = "mean"
        ' Birim fiyat (değer = miktar × birim) toplanmaz, ortalaması alınır
        If bestC = prP And prV > 0 Then oXAgg(oNX) = "mean"
        used = used & bestC & ","
    Next k
    ' Programın fark ettikleri
    OzFindClosed
    If oTgt > 0 Then OzNoteAdd T2(mPNames(oTgt) & ", " & mPNames(oMain) & " ile çok yakın ilerliyor ve daha yuvarlak sayılardan oluşuyor; plan ya da hedef olarak okundu.", mPNames(oTgt) & " moves very closely with " & mPNames(oMain) & " and has rounder numbers; read as a plan or target.")
    If prV > 0 Then OzNoteAdd T2(mPNames(prV) & " = " & mPNames(prQ) & " × " & mPNames(prP) & " ilişkisi bulundu.", "Found the relationship " & mPNames(prV) & " = " & mPNames(prQ) & " × " & mPNames(prP) & ".")
    If thT > 0 Then OzNoteAdd T2(mPNames(thQ) & ", " & mPNames(thT) & " ile karşılaştırıldı (eşik gibi duruyor).", mPNames(thQ) & " was compared with " & mPNames(thT) & " (it looks like a threshold).")
    If oExp > 0 Then OzNoteAdd mPNames(oExp) & " ileriye uzanan bir tarih; yaklaşan ve geçen tarihler sayıldı."
    ' Kullanıcı "hiçbiri, yalnız kayıtları say" dediyse sayı sütunları yan kart olarak da toplanmaz
    If oForceCount Then
        oNX = 0
        oNR = 0
    End If
    If oNR > 0 And Not oRPct(1) Then
        OzNoteAdd T2(mPNames(oRSm) & " başına " & mPNames(oMain) & " gösterildi.", mPNames(oMain) & " per " & mPNames(oRSm) & " is shown.")
    ElseIf oNR > 0 Then
        OzNoteAdd T2(mPNames(oRNum(1)) & ", " & mPNames(oMain) & " ile birlikte artıyor; oranı gösterildi.", mPNames(oRNum(1)) & " rises together with " & mPNames(oMain) & "; the ratio is shown.")
    End If
End Sub

Private Function OzProfName(ByVal p As String) As String
    Select Case p
        Case "stok": OzProfName = T2("Kalem kalem durum listesi", "Item-by-item status list")
        Case "zaman": OzProfName = T2("Zamana yayılan kayıtlar", "Records over time")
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
        If oQty > 0 Then s = s & " · miktar: " & OzNm(oQty)
        If oVal > 0 Then
            s = s & " · değer: " & OzNm(oVal)
        ElseIf oPrice > 0 Then
            s = s & " · birim: " & OzNm(oPrice)
        End If
        If oMin > 0 Then s = s & " · eşik: " & OzNm(oMin)
        If oMove > 0 Then s = s & " · kayıt tarihi: " & OzNm(oMove)
        If oExp > 0 Then s = s & " · ileri tarih: " & OzNm(oExp)
        If oSeries Then s = s & " · rapor tarihi: " & OzNm(oDate)
    Else
        If oMain > 0 Then
            s = s & " · ölçü: " & OzNm(oMain)
            If oAgg = "mean" Then s = s & " (ortalama)"
        End If
        If oProf = "zaman" Then s = s & " · tarih: " & OzNm(oDate)
        If oTgt > 0 Then s = s & " · plan: " & OzNm(oTgt)
    End If
    If oND > 0 Then
        s = s & " · kırılım: " & OzNm(oDims(1))
        If oND > 1 Then s = s & ", " & OzNm(oDims(2))
    End If
    OzRolesText = s
End Function

' Kullanıcı düzeltir: numaralı listeden seçer
Private Function OzPickCol(ByVal prompt As String, ByVal kind As Long, ByVal cur As Long, ByRef res As Long) As Boolean
    Dim s As String, c As Long, ans As String, n As Long, idx() As Long
    ReDim idx(0 To mPN)
    s = prompt & vbCrLf & "0 = (yok)" & vbCrLf
    For c = 1 To mPN
        If mPKind(c) = kind Or (kind = K_CAT And OzIsDim(c)) Then
            n = n + 1
            idx(n) = c
            s = s & n & " = " & mPNames(c) & IIf(c = cur, "  (şimdiki)", "") & vbCrLf
        End If
    Next c
    If Not AskTextUI(s, "", ans) Then Exit Function
    If Not IsDigitsOnly(ans) Then Exit Function
    If CLng(ans) > n Then Exit Function
    res = idx(CLng(ans))
    OzPickCol = True
End Function

' Ana sayıdan emin değilken sorulur (tarayıcıdaki ozAskMain). Her aday iki satırdır: programın tahmin ettiği hesap önce.
' 1 her zaman programın tahminidir; 0 = yalnız kayıtları say. Seçim sütun adıyla hatırlanır ve roller yeniden okunur.
Private Function OzAskMain() As Boolean
    Dim cand(1 To 3) As Long, nC As Long, c As Long, k As Long, i As Long, s As String, ans As String, v As Long, g As String, o As String, ex As String, nx As Long, vv As Variant, best As Long
    Dim usedC() As Boolean, why As String, pick As Long, agg As String
    ReDim usedC(1 To mPN)
    cand(1) = oMain
    usedC(oMain) = True
    nC = 1
    ' Ötekiler: toplanabilenler önce, toplamı büyük olan önce
    For k = 2 To 3
        best = 0
        For c = 1 To mPN
            If Not usedC(c) And mPKind(c) = K_NUM And mPUniq(c) > 1 And OzOk(c) Then
                If best = 0 Then
                    best = c
                ElseIf (OzNonAdd(c) = OzNonAdd(best) And Abs(oSt(c, 2)) > Abs(oSt(best, 2))) Or (Not OzNonAdd(c) And OzNonAdd(best)) Then
                    best = c
                End If
            End If
        Next c
        If best > 0 Then
            nC = nC + 1
            cand(nC) = best
            usedC(best) = True
        End If
    Next k
    Select Case oConfWhy
        Case "int": why = T2("Sayılar tam sayı ve adı bir ölçü söylemiyor; numara da olabilir.", "The values are whole numbers and the name does not say what they measure; they could be codes.")
        Case "many": why = T2("Birden çok sayı sütunu var; hangisinin bu raporun sayısı olduğunu dosya söylemiyor.", "There are several number columns; the file does not say which one this report is about.")
        Case "small": why = T2("Dosyada az satır var; sayının ne olduğuna karar vermek için kanıt az.", "The file has few rows; there is little evidence to decide what the number is.")
        Case "meas": why = T2("Sayı sütunları ölçüm gibi duruyor (bir değerin çevresinde dağılıyor); toplamı anlamlı olmayabilir.", "The number columns look like measurements (spread around a typical value); their total may not mean anything.")
        Case "sure": why = T2("Bu bir süre; toplamı mı ortalaması mı anlamlı, sayının kendisi söylemiyor.", "This is a duration; whether its total or its average is meaningful cannot be told from the numbers.")
        Case Else: why = T2("Bu sütun bir puan ya da kod gibi duruyor; toplanıp toplanmayacağı belli değil.", "This column looks like a score or a code; it is unclear whether it should be summed.")
    End Select
    s = T2("Bu raporun ana sayısı hangisi?", "Which number is this report about?") & vbCrLf & why & vbCrLf & vbCrLf
    For k = 1 To nC
        c = cand(k)
        If k = 1 Then g = oAgg Else g = OzAggOf(c)
        vv = oNV(c)
        ex = ""
        nx = 0
        For i = 1 To oRows
            If nx < 3 Then
                If Not IsEmpty(vv(i)) Then
                    If InStr(", " & ex & ", ", ", " & OzTxtNum(CDbl(vv(i))) & ", ") = 0 Then
                        If nx > 0 Then ex = ex & ", "
                        ex = ex & OzTxtNum(CDbl(vv(i)))
                        nx = nx + 1
                    End If
                End If
            End If
        Next i
        s = s & mPNames(c) & "  (" & T2("örnek: ", "e.g. ") & ex & ")" & vbCrLf
        If g = "mean" Then
            s = s & "  " & (2 * k - 1) & " = " & T2("ortalaması: ", "average: ") & OzTxtNum(oSt(c, 3)) & vbCrLf & "  " & (2 * k) & " = " & T2("toplamı: ", "sum: ") & OzTxtNum(oSt(c, 2)) & vbCrLf
        Else
            s = s & "  " & (2 * k - 1) & " = " & T2("toplamı: ", "sum: ") & OzTxtNum(oSt(c, 2)) & vbCrLf & "  " & (2 * k) & " = " & T2("ortalaması: ", "average: ") & OzTxtNum(oSt(c, 3)) & vbCrLf
        End If
    Next k
    s = s & "0 = " & T2("Hiçbiri: yalnız kayıtları say", "None of these: just count the records")
    If Not AskTextUI(s, "1", ans) Then Exit Function
    ans = Trim$(ans)
    If Not IsDigitsOnly(ans) Then Exit Function
    v = CLng(ans)
    If v > 2 * nC Then Exit Function
    If v = 0 Then
        oForceCount = True
    Else
        pick = cand((v + 1) \ 2)
        If pick = oMain Then g = oAgg Else g = OzAggOf(pick)
        If v Mod 2 = 1 Then
            agg = g
        ElseIf g = "mean" Then
            agg = "sum"
        Else
            agg = "mean"
        End If
        OzColLearn pick, agg
    End If
    OzRoles oProf
    If oMain = 0 And oProf <> "liste" Then oProf = "liste"
    OzAskMain = True
End Function

Private Function OzFix() As Boolean
    Dim ans As String, c As Long, p As String
    If Not AskTextUI(T2("Veri türü?", "Data type?") & vbCrLf & "1 = " & OzProfName("zaman") & vbCrLf & "2 = " & OzProfName("stok") & vbCrLf & "3 = " & OzProfName("liste"), IIf(oProf = "zaman", "1", IIf(oProf = "stok", "2", "3")), ans) Then Exit Function
    Select Case Trim$(ans)
        Case "1": p = "zaman"
        Case "2": p = "stok"
        Case Else: p = "liste"
    End Select
    OzRoles p
    If oProf = "stok" Then
        If Not OzPickCol(LX("Miktar hangi sütunda?"), K_NUM, oQty, c) Then Exit Function
        oQty = c
        If Not OzPickCol(LX("Değer sütunu (yoksa 0, miktar × birim hesaplanır)?"), K_NUM, oVal, c) Then Exit Function
        oVal = c
        If oVal = 0 Then
            If Not OzPickCol(LX("Birim sütunu (değer = miktar × birim)?"), K_NUM, oPrice, c) Then Exit Function
            oPrice = c
        End If
        If Not OzPickCol(LX("Eşik sütunu (miktar bunun altında mı)?"), K_NUM, oMin, c) Then Exit Function
        oMin = c
        If Not OzPickCol(LX("Kayıt tarihi (yaş hesabı)?"), K_DATE, oMove, c) Then Exit Function
        oMove = c
        If Not OzPickCol(LX("İleri tarih (yaklaşan / geçen)?"), K_DATE, oExp, c) Then Exit Function
        oExp = c
        If oVal > 0 Then oMain = oVal Else oMain = oQty
    Else
        If Not OzPickCol(LX("Ana ölçü hangi sütun?"), K_NUM, oMain, c) Then Exit Function
        oMain = c
        If oProf = "zaman" Then
            If Not OzPickCol(LX("Tarih sütunu?"), K_DATE, oDate, c) Then Exit Function
            oDate = c
            If oDate = 0 Then oProf = "liste"
        End If
        If Not OzPickCol(LX("Plan / hedef sütunu?"), K_NUM, oTgt, c) Then Exit Function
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
    If Not OzPickCol(LX("Ana kırılım?"), K_CAT, oDims(1), c) Then Exit Function
    If c > 0 Then
        oDims(1) = c
        If oND = 0 Then oND = 1
    End If
    OzFix = True
End Function

' ---------- Biçim yardımcıları (formül parçaları; yerel ayardan bağımsız) ----------
Private Function OzFN(ByVal a As String) As String
    OzFN = "IF(ABS(" & a & ")>=1E6,FIXED(" & a & "/1E6,1)&""" & T2(" Mn", "M") & """,IF(ABS(" & a & ")>=1E4,FIXED(" & a & "/1E3,1)&""" & T2(" bin", "K") & """,FIXED(" & a & ",IF(ABS(" & a & ")<100,1,0))))"
End Function
Private Function OzFP(ByVal a As String, ByVal signed As Boolean) As String
    If OtoEN() Then
        If signed Then
            OzFP = "IF(" & a & ">=0,""+"",""−"")&FIXED(ABS(" & a & ")*100,1)&""%"""
        Else
            OzFP = "FIXED(" & a & "*100,1)&""%"""
        End If
    ElseIf signed Then
        OzFP = "IF(" & a & ">=0,""+"",""−"")&""%""&FIXED(ABS(" & a & ")*100,1)"
    Else
        OzFP = """%""&FIXED(" & a & "*100,1)"
    End If
End Function
Private Function OzFSN(ByVal a As String) As String
    OzFSN = "IF(" & a & ">0,""+"",IF(" & a & "<0,""−"",""""))&" & OzFN("ABS(" & a & ")")
End Function
Private Function OzFD(ByVal a As String, ByVal g As String) As String
    Dim m As String
    If OtoEN() Then
        m = "CHOOSE(MONTH(" & a & "),""January"",""February"",""March"",""April"",""May"",""June"",""July"",""August"",""September"",""October"",""November"",""December"")"
    Else
        m = "CHOOSE(MONTH(" & a & "),""Ocak"",""Şubat"",""Mart"",""Nisan"",""Mayıs"",""Haziran"",""Temmuz"",""Ağustos"",""Eylül"",""Ekim"",""Kasım"",""Aralık"")"
    End If
    If g = "month" Then
        OzFD = m & "&"" ""&YEAR(" & a & ")"
    ElseIf g = "year" Then
        OzFD = "YEAR(" & a & ")"
    ElseIf g = "quarter" Then
        OzFD = "YEAR(" & a & ")&"" " & T2("Ç", "Q") & """&INT((MONTH(" & a & ")+2)/3)"
    ElseIf g = "week" Then
        If OtoEN() Then
            OzFD = """week of ""&DAY(" & a & ")&"" ""&" & m & "&"" ""&YEAR(" & a & ")"
        Else
            OzFD = "DAY(" & a & ")&"" ""&" & m & "&"" ""&YEAR(" & a & ")&"" haftası"""
        End If
    Else
        OzFD = "DAY(" & a & ")&"" ""&" & m & "&"" ""&YEAR(" & a & ")"
    End If
End Function
Private Function OzVS(ByVal w As String) As String
    OzVS = T2(LCase$(w) & " göre", "vs " & w)
End Function
Private Function OzAll() As String
    OzAll = T2("(Tümü)", "(All)")
End Function
Private Function OzDF() As String
    OzDF = T2("dd.mm.yyyy", "[$-409]d mmm yyyy")
End Function
Private Function OzTxtPct(ByVal x As Double) As String
    If OtoEN() Then
        OzTxtPct = IIf(x >= 0, "+", "−") & Format$(Abs(x) * 100, "0.0") & "%"
    Else
        OzTxtPct = IIf(x >= 0, "+", "−") & "%" & Format$(Abs(x) * 100, "0.0")
    End If
End Function
Private Function OzTxtNum(ByVal x As Double) As String
    If Abs(x) >= 1000000# Then
        OzTxtNum = Format$(x / 1000000#, "0.0") & T2(" Mn", "M")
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
    mOS.Cells(8, c).Font.Size = 10
    mOS.Cells(8, c).Font.Color = RGB(102, 117, 127)
    If Left$(subF, 1) = "=" Then
        mOS.Cells(9, c).Formula = subF
    Else
        mOS.Cells(9, c).Value = "'" & subF
    End If
    mOS.Cells(9, c).Font.Size = 9
    mOS.Cells(9, c).Font.Color = RGB(138, 151, 159)
    mOS.Cells(10, c).Formula = f
    mOS.Cells(10, c).NumberFormat = fmt
    mOS.Cells(10, c).Font.Size = 20
    mOS.Cells(10, c).Font.Bold = True
    mOS.Cells(10, c).Font.Color = RGB(31, 45, 58)
    mOS.Cells(10, c).HorizontalAlignment = -4131
    mOS.Cells(10, c).IndentLevel = 1
    ' Büyük sayı tek sütuna sığmaz (####): değer hücresi iki sütuna yayılır
    On Error Resume Next
    mOS.Range(mOS.Cells(10, c), mOS.Cells(10, c + 1)).Merge
    Err.Clear
    On Error GoTo 0
    If Len(dF) > 0 Then mOS.Cells(11, c).Formula = dF
    mOS.Cells(11, c).Font.Size = 10
    mOS.Cells(11, c).Font.Color = RGB(63, 78, 89)
    mOS.Range(mOS.Cells(8, c), mOS.Cells(12, c + 1)).Interior.Color = RGB(244, 247, 249)
    ' Kartın üstünde ince renkli çizgi (tarayıcı çıktısıyla aynı)
    On Error Resume Next
    With mOS.Range(mOS.Cells(8, c), mOS.Cells(8, c + 1)).Borders(8)
        .LineStyle = 1
        .Weight = -4138
        .Color = RGB(47, 93, 124)
    End With
    Err.Clear
    On Error GoTo 0
    ' Uzun başlık ve açıklama yandaki karta taşmasın: iki sütuna yayılır, satır kaydırılır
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
        .VerticalAlignment = IIf(r = 8, -4108, -4160)
        .HorizontalAlignment = -4131
        .IndentLevel = 1
    End With
    Err.Clear
End Sub

' Elle hedef girilmeden kart boş durmasın: yazılar formülle, zemin koşullu biçimle yalnız hedef varken görünür
Private Sub OzCardWhen(ByVal i As Long, ByVal lbl As String)
    Dim c As Long
    c = 2 + (i - 1) * 3
    mOS.Cells(8, c).Formula = "=IF($AB$7<>0,""" & OzQ(lbl) & ""","""")"
    On Error Resume Next
    mOS.Range(mOS.Cells(8, c), mOS.Cells(8, c + 1)).Borders(8).LineStyle = -4142
    With mOS.Range(mOS.Cells(8, c), mOS.Cells(12, c + 1))
        .Interior.Pattern = -4142
        .FormatConditions.Add Type:=2, Formula1:="=$AB$7<>0"
        .FormatConditions(1).Interior.Color = RGB(244, 247, 249)
    End With
    Err.Clear
End Sub

' Tablo başlıkları: küçük gri yazı ve ince alt çizgi; bölüm adı koyu (tarayıcı çıktısıyla aynı)
Private Sub OzTableLook()
    Dim c As Object, co As Object, o As Object, yalniz As Boolean
    On Error Resume Next
    For Each c In mOS.Range("B56:Z57,B71:Z72").Cells
        If Len(c.Text) > 0 And c.Font.Bold Then
            If c.Row = 56 Or c.Row = 71 Then
                c.Font.Size = 12
                c.Font.Color = RGB(31, 45, 58)
            Else
                c.Font.Size = 10
                c.Font.Color = RGB(102, 117, 127)
                c.Borders(9).LineStyle = 1
                c.Borders(9).Color = RGB(159, 176, 188)
            End If
        End If
    Next c
    ' Yanında başka grafik olmayan grafik sayfanın enini doldurur
    For Each co In mOS.ChartObjects
        yalniz = True
        For Each o In mOS.ChartObjects
            If o.Name <> co.Name And o.Top < co.Top + co.Height And o.Top + o.Height > co.Top Then yalniz = False
        Next o
        If yalniz Then
            co.Left = mOS.Range("B1").Left
            co.Width = mOS.Range("Q1").Left - co.Left
        End If
    Next co
    Err.Clear
End Sub

' Kart ve tablo sayı biçimi: tam sayılı toplam virgülsüz, ötekiler iki ondalık ("64," gibi yarım biçim çıkmasın)
Private Function OzNF(ByVal c As Long, ByVal agg As String) As String
    OzNF = "#,##0.00"
    If c < 1 Then
        OzNF = "#,##0"
    ElseIf agg <> "mean" And oSt(c, 6) >= 0.95 Then
        OzNF = "#,##0"
    End If
End Function

' Kaynak sütunun özet sayfasındaki adı. Ad, ilk veri satırından son dolu satıra kadar uzanır
' (INDEX ile; geçici olmayan formül): veri altına yeni ay yapıştırılınca özet onu da hesaba katar.
' Ad tanımlanamazsa (eski sürüm, koruma) sabit aralığa döner.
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
    ' İlk adda sağlama: ad bu veride doğru satır sayısını vermiyorsa (ör. ayraçları farklı okuyan uygulama) adsız devam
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

' Sütun başlığından Excel adı: Türkçe harfler sadeleşir, harf/rakam dışı _ olur, başa v_ (hücre adresine benzemesin)
Private Function OzNameSafe(ByVal s As String) As String
    Dim i As Long, ch As String, o As String, a As String, b As String
    a = "çğıöşüÇĞİÖŞÜ"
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

' Grafik ölçeği (tarayıcı çıktısındaki ozxl.js ile aynı): değerler 60 sütun sağdaki yardımcı sütunda canlı formülle
' bine ya da milyona bölünür, başlık birimi hücreden alır. Etiket ve eksen yerleşik General biçiminde: özel biçim
' Türkçe Windows'ta grafiğe bağlanınca ayraçlarıyla saklanıp yanlış okunuyor ("#.##0" -> 40,0).
' Satırlar: r1-1 başlık kopyası, r1-2 en büyük mutlak değer, r1-3 ölçek (10 bin ve üstü bin, 1 milyon ve üstü milyon), r1-4 grafik başlığı.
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

' Kartın altındaki Hesap satırı: sayının nasıl bulunduğu
Private Sub OzCalc(ByVal i As Long, ByVal f As String)
    Dim c As Long
    c = 2 + (i - 1) * 3
    If Left$(f, 1) = "=" Then
        mOS.Cells(12, c).Formula = f
    Else
        mOS.Cells(12, c).Value = "'" & f
    End If
    mOS.Cells(12, c).Font.Size = 8
    mOS.Cells(12, c).Font.Color = RGB(138, 151, 159)
End Sub

Private Function OzQ(ByVal s As String) As String
    OzQ = Replace(s, """", "")
End Function

Private Function OzDelta(ByVal a As String, ByVal b As String, ByVal word As String) As String
    OzDelta = "=IF(N(" & b & ")=0,"""",IF(" & a & ">=" & b & ",""▲ "",""▼ "")&" & OzFP(a & "/" & b & "-1", True) & "&"" " & word & """)"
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
    ' Grafik çizilemezse özet yine kurulur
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
    ' Seri adı tablo başlığından (tarayıcı çıktısında da öyle): lejantta ölçünün adı görünür
    s.Name = "='" & mOS.Name & "'!" & mOS.Cells(yr.Row - 1, yr.Column).Address
    ch.HasTitle = True
    ch.ChartTitle.Text = title
    ' Başlık hücreden: ölçek birimi (bin/milyon) dönem değişince de doğru kalır
    ch.ChartTitle.Formula = "='" & mOS.Name & "'!" & tCell.Address
    ch.ChartTitle.Font.Size = 12
    ch.ChartTitle.Font.Bold = True
    ch.ChartTitle.Font.Color = RGB(31, 45, 58)
    ch.ChartTitle.Left = 6
    ch.ChartTitle.Top = 4
    ch.ChartArea.Format.Line.Visible = 0
    ch.HasLegend = Not (y2 Is Nothing)
    ' Yardımcı sütunlar gizli: grafik gizli hücreleri de çizsin
    ch.PlotVisibleOnly = False
    If kind = 57 Then
        ch.Axes(1).ReversePlotOrder = True
        ' Kategori adları eksi çubukların üstüne binmesin: eksenin dışında
        ch.Axes(1).TickLabelPosition = -4134
        s.Format.Fill.ForeColor.RGB = RGB(42, 120, 214)
    End If
    ' Veri etiketleri: çubukta hepsi, çizgide 13 noktaya kadar hepsi, fazlasında son nokta
    ' Biçim kaynak hücrelere yazılır (hücre biçimi Windows dilinden bağımsızdır); etiket ve eksen ona bağlanır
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
        s.MarkerStyle = 8
        s.MarkerSize = 5
        s.MarkerBackgroundColor = RGB(42, 120, 214)
        s.MarkerForegroundColor = RGB(42, 120, 214)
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
        ch.Legend.Position = -4160
    End If
    ' Excel yakın değerlerde ekseni sıfırdan başlatmaz; çubuğun boyu tutarla orantılı kalsın
    If kind = 57 And Not oFark Then
        yr.Calculate
        If Application.WorksheetFunction.Min(yr) >= 0 Then ch.Axes(2).MinimumScale = 0
    End If
    oFark = False
    ' Sayı etikette yazar: kılavuz ve değer ekseni yok
    ch.Axes(2).HasMajorGridlines = False
    ch.Axes(2).Delete
    ch.Axes(1).MajorTickMark = -4142
    ch.Axes(1).TickLabels.Font.Color = RGB(31, 45, 58)
    ch.Axes(1).Border.Color = RGB(197, 207, 214)
    If kind = 57 Or kind = 51 Then ch.ChartGroups(1).GapWidth = 45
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

' ---------- Ara toplam satırları ----------
Private Function OzIsTotal(ByVal v As Variant) As Boolean
    Dim f As String
    If VarType(v) <> vbString Then Exit Function
    f = Fold(CStr(v))
    OzIsTotal = (f = "toplam" Or f = "genel toplam" Or f = "ara toplam" Or f = "total" Or f = "grand total" Or f = "subtotal" Or f = "sub total" Or f = "sum")
End Function

Private Sub OzFindTotals()
    Dim c As Long, v As Variant, i As Long, k As Long, u As Variant, lf As Boolean, x As Double
    oTotCol = 0
    oNSkip = 0
    ReDim oSkip(1 To oRows)
    For c = 1 To mPN
        If mPKind(c) = K_CAT Or mPKind(c) = K_TEXT Then
            v = OzCol(c)
            For i = 1 To oRows
                lf = False
                If OzIsTotal(v(i)) Then
                    ' Solunda sayı olan "total" bir nottur, satır toplam değildir
                    For k = 1 To c - 1
                        If mPKind(k) = K_NUM Then
                            u = OzCol(k)
                            If OzNum(u(i), x) Then lf = True
                        End If
                    Next k
                    lf = Not lf
                End If
                If lf Then
                    If Not oSkip(i) Then
                        oSkip(i) = True
                        oNSkip = oNSkip + 1
                    End If
                    If oTotCol = 0 Then oTotCol = c
                End If
            Next i
        End If
    Next c
    If oCur > 0 Then
        v = OzCol(oCur)
        For i = 1 To oRows
            If CStr(v(i)) <> oCurV Then oSkip(i) = True
        Next i
    End If
    OzFindOutliers
End Sub

' Aykırı satır: sayı sütununda çeyrekler açıklığının 10 katı dışında, sütunun %1'inden az, geri kalan en büyük değerin
' en az 10 katı (basamak kayması), toplam en çok 5 satır
' (tarayıcıdaki data.js ile aynı). Bu satırlar hesaba katılmaz; $B$4 "Dahil" yapılınca formüller onları da sayar.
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
                    ' Yalnız basamak kayması gibi duranlar: geri kalan en büyük değerin en az 10 katı (tarayıcıdaki gibi)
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

' Aykırı satır notu: hangi değer hesaba katılmadı (tarayıcıdaki ozOutNote ile aynı)
Private Function OzOutNote() As String
    Dim k As Long, ex As String
    For k = 1 To UBound(oOutC)
        If k <= 2 Then
            If Len(ex) > 0 Then ex = ex & ", "
            ex = ex & mPNames(oOutC(k)) & " " & Format$(oOutV(k), "#,##0")
        End If
    Next k
    OzOutNote = oNOut & T2(" aykırı satır hesaba katılmadı (", " outlier rows were left out (") & ex & ")."
End Function

' Sayı, formülde yerel ayardan bağımsız yazılır (ölçüt metni Excel'de birleştirilirken yerel ayara çevrilir)
Private Function OzNumLit(ByVal x As Double) As String
    OzNumLit = Trim$(Str$(x))
End Function

' ---------- Süzgeçler: açılır listeler, bütün formüllere bağlı ----------
Private Sub OzFilters()
    Dim k As Long, c As Long, v As Variant, keys As Object, i As Long, n As Long, key As String, col As Long, lc As Long
    oNF = 0
    For k = IIf(oCur > 0, 0, 1) To oND
        If oNF < 3 Then
            If k = 0 Then c = oCur Else c = oDims(k)
            oNF = oNF + 1
            oFDim(oNF) = c
            col = 11 + (oNF - 1) * 3
            lc = 29 + oNF
            mOS.Cells(5, col).Value = "'" & mPNames(c)
            mOS.Cells(5, col).Font.Bold = True
            oFCell(oNF) = OA(5, col + 1)
            If mPExp(c) Then
                mOS.Cells(5, col + 1).NumberFormat = "@" ' listeden seçilen 1E5 kodu sayıya dönmesin
                ' Süzgecin ölçütleri gizli hücrelerde (AN14:AP18) bir kez hesaplanır, toplam formülleri oraya bakar
                For i = 1 To 5
                    mOS.Cells(13 + i, 39 + oNF).Formula = "=IF(" & oFCell(oNF) & "=""" & OzAll() & """,""<>""&CHAR(1)," & ExpCrit(oFCell(oNF), i, mPExpK(c)) & ")"
                Next i
            End If
            If c = oCur Then mOS.Cells(5, col + 1).Value = "'" & oCurV Else mOS.Cells(5, col + 1).Value = OzAll()
            mOS.Cells(5, col + 1).Interior.Color = RGB(255, 247, 214)
            mOS.Cells(4, lc).Value = "'" & mPNames(c)
            mOS.Cells(5, lc).Value = OzAll()
            v = OzCol(c)
            Set keys = NewSet()
            n = 0
            For i = 1 To oRows
                If Not oSkip(i) Or c = oCur Then
                    key = OzKey(v(i))
                    If Len(key) > 0 And n < 300 Then
                        If IndexGet(keys, key) = 0 Then
                            n = n + 1
                            IndexPut keys, key, n
                            If VarType(v(i)) = vbString Or mPExp(c) Then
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
            mOS.Cells(5, col + 1).Validation.Add Type:=3, AlertStyle:=1, Formula1:="=" & OA(IIf(c = oCur, 6, 5), lc) & ":" & OA(5 + n, lc)
            Err.Clear
            On Error GoTo 0
        End If
    Next k
    If oNF > 0 Then
        mOS.Range("K4").Value = "'" & T2("Süzgeç", "Filter")
        mOS.Range("K4").Font.Color = RGB(102, 117, 127)
    End If
End Sub

' SUMIFS/COUNTIFS için ek ölçüt çiftleri (başında virgül); exceptCol süzgeci dışarıda bırakılır
Private Function OzFS(ByVal exceptCol As Long) As String
    Dim k As Long, i As Long, s As String, r As String
    For k = 1 To oNF
        If oFDim(k) <> exceptCol Then
            If mPExp(oFDim(k)) Then
                For i = 1 To 5
                    s = s & "," & OzSrc(oFDim(k)) & "," & OA(13 + i, 39 + k)
                Next i
            Else
                s = s & "," & OzSrc(oFDim(k)) & ",IF(" & oFCell(k) & "=""" & OzAll() & """,""<>""&CHAR(1)," & oFCell(k) & ")"
            End If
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

' SUMPRODUCT için çarpan (başında *)
Private Function OzFM(ByVal exceptCol As Long) As String
    Dim k As Long, s As String, r As String
    For k = 1 To oNF
        If oFDim(k) <> exceptCol Then
            ' Kod sütununun süzgeç hücresi metindir; hücrede sayı duran 12 de tutsun diye iki taraf metin karşılaştırılır
            r = IIf(mPExp(oFDim(k)), "&""""", "")
            s = s & "*((" & oFCell(k) & "=""" & OzAll() & """)+(" & OzSrc(oFDim(k)) & r & "=" & oFCell(k) & r & ")>0)"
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

' Bozuk kodlanmış Türkçe (Ä° → İ) veri aralığında: sayar, fixIt ise hücreye onarılmış değeri yazar.
' Formüllü hücreye dokunmaz. Tarayıcıdaki gibi yalnız iki baytlık kalıplar (FixMojibakePairs).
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
                        If Len(ex) = 0 Then ex = t & " → " & f
                        If fixIt Then rng.Cells(r, c).Value = "'" & f   ' tırnaksız yazılan "1E5" 100000, "007" 7 olur
                    End If
                End If
            End If
        Next c
    Next r
    OzMojScan = n
End Function

' Farklı yazımlar (tarayıcıdaki "Farklı yazımları birleştir" ile aynı kural): harf büyüklüğü, Türkçe karakter,
' baştaki/sondaki boşluk ve noktalama farkı aynı değer sayılır. Doğru yazım: önce düzgün büyük/küçük harf, sonra Türkçe
' karakterli olan, sonra en sık geçen. Sayı ve tarih sütunlarına, formüllü hücrelere dokunulmaz.
' fixIt ise farklı yazılmış hücrelere doğru yazım yazılır. ex: ilk örnek, notes: sütun başına not (vbLf ile).
Private Function OzVarScan(ByVal fixIt As Boolean, ByRef ex As String, ByRef notes As String) As Long
    Dim rng As Object, v As Variant, fm As Variant, r As Long, c As Long, t As String, n As Long, k As String
    Dim m As Object, ix As Long, nG As Long, gN() As Long, gTo() As String, j As Long, vv() As String, vc() As Long
    Dim i As Long, nMul As Long, colEx As String, exSp As String, nAp As Long, apEx As String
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
            ' Her grup için en çok 16 farklı yazım tutulur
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
                ReDim gTo(1 To 16, 1 To nG)
                nMul = 0
                nAp = 0
                colEx = ""
                apEx = ""
                For i = 1 To nG
                    OzVarSplit i, gN(i), vv, vc, gTo, nMul, colEx, nAp, apEx
                Next i
                For r = 1 To UBound(v, 1)
                    If VarType(v(r, c)) = vbString Then
                        If Left$(CStr(fm(r, c)), 1) <> "=" Then
                            k = OzVarKey(OzVarClean(CStr(v(r, c))))
                            If Len(k) > 0 Then
                                ix = IndexGet(m, k)
                                t = OzVarClean(CStr(v(r, c)))
                                For j = 1 To gN(ix)
                                    If vv(j, ix) = t Then Exit For
                                Next j
                                ' Tabloya sığmayan (17. ve sonrası) yazım: uyan ilk kümeye, yoksa olduğu gibi
                                If j > gN(ix) Then
                                    For j = 1 To gN(ix)
                                        If SameSpell(OzVarEdge(gTo(j, ix)), OzVarEdge(t)) Then Exit For
                                    Next j
                                End If
                                If j <= gN(ix) Then t = gTo(j, ix)
                                If CStr(v(r, c)) <> t Then
                                    n = n + 1
                                    ' Tek fark fazla boşluksa da örnek yazılır; boşluk görünsün diye tırnakla
                                    If Len(exSp) = 0 Then exSp = mPNames(c) & ": """ & CStr(v(r, c)) & """ → """ & t & """"
                                    If fixIt Then rng.Cells(r, c).Value = "'" & t   ' tırnaksız yazılan "1E5" 100000, "007" 7 olur
                                End If
                            End If
                        End If
                    End If
                Next r
                If nMul > 0 Then
                    notes = notes & mPNames(c) & ": " & nMul & T2(" değerin farklı yazımları birleşti. Örnek: ", " values had spelling variants merged. Example: ") & colEx & vbLf
                    If Len(ex) = 0 Then ex = mPNames(c) & ": " & colEx
                End If
                If nAp > 0 Then notes = notes & mPNames(c) & ": " & nAp & T2(" değer yalnız işaretle ya da Türkçe harfle ayrılıyor; ayrı sayıldı. Örnek: ", " values differ only by a sign or a Turkish letter; they were counted separately. Example: ") & apEx & vbLf
            End If
        End If
    Next c
    If Len(ex) = 0 Then ex = exSp
    OzVarScan = n
End Function

' Sade hâli aynı olan yazımları kümeler ve her yazımın doğrusunu gTo'ya yazar. Yazım bir kümeye ancak kümedeki her yazımla aynıysa
' girer (SameSpell); 250 ile -250, KIL ile KİL ayrı kalır. Web'deki eşi: clusterSpell
Private Sub OzVarSplit(ByVal g As Long, ByVal n As Long, ByRef vv() As String, ByRef vc() As Long, ByRef gTo() As String, ByRef nMul As Long, ByRef colEx As String, ByRef nAp As Long, ByRef apEx As String)
    Dim o(1 To 16) As Long, kn(1 To 16) As Long, lw(1 To 16) As String, i As Long, j As Long, k As Long, nK As Long, x As Long, ok As Boolean, sh As Long, t As String
    If n = 1 Then
        gTo(1, g) = vv(1, g)
        Exit Sub
    End If
    ' Önce en iyi yazım
    For i = 1 To n
        x = i
        j = i - 1
        Do While j >= 1
            If Not OzVarBetter(vv(x, g), vc(x, g), vv(o(j), g), vc(o(j), g)) Then Exit Do
            o(j + 1) = o(j)
            j = j - 1
        Loop
        o(j + 1) = x
    Next i
    For i = 1 To n
        lw(i) = OzTrLower(OzVarEdge(vv(o(i), g)))
    Next i
    ' Büyük/küçük harfi farklı olanlar birlikte; sınıf bir kümeye ancak oradaki her yazımla aynıysa girer
    For i = 1 To n
        If kn(i) = 0 Then
            For k = 1 To nK + 1
                ok = True
                For j = 1 To n
                    If kn(j) = k Then
                        For x = i To n
                            If ok And lw(x) = lw(i) Then ok = SameSpell(OzVarEdge(vv(o(j), g)), OzVarEdge(vv(o(x), g)))
                        Next x
                    End If
                Next j
                If ok Then Exit For
            Next k
            If k > nK Then nK = k
            For x = i To n
                If lw(x) = lw(i) Then kn(x) = k
            Next x
        End If
    Next i
    For k = 1 To nK
        x = 0
        sh = 0
        t = ""
        For i = 1 To n
            If kn(i) = k Then
                If x = 0 Then
                    x = o(i)
                Else
                    If sh < 3 Then t = t & IIf(sh > 0, ", ", "") & vv(o(i), g)
                    sh = sh + 1
                End If
                gTo(o(i), g) = vv(x, g)
            End If
        Next i
        If sh > 0 Then
            nMul = nMul + 1
            If Len(colEx) = 0 Then colEx = t & " → " & vv(x, g)
        End If
        If nK > 1 And nAp = 0 And k <= 3 Then apEx = apEx & IIf(k > 1, ", ", "") & vv(x, g)
    Next k
    If nK > 1 Then nAp = nAp + 1
End Sub

' Baştaki ve sondaki madde işareti, ünlem ve üç nokta sayılmaz. Web'deki eşi: edgeTrim
Private Function OzVarEdge(ByVal s As String) As String
    Dim z As String
    z = " " & ChrW$(8226) & ChrW$(183) & ChrW$(8230) & "!?"
    Do While Len(s) > 0
        If InStr(z, Left$(s, 1)) = 0 Then Exit Do
        s = Mid$(s, 2)
    Loop
    Do While Len(s) > 0
        If InStr(z, Right$(s, 1)) = 0 Then Exit Do
        s = Left$(s, Len(s) - 1)
    Loop
    OzVarEdge = s
End Function

' Boşlukları tek boşluğa indirip baştan/sondan kırpar (tarayıcı okurken aynısını yapar)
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

' Birleştirme anahtarı: sadeleştirilmiş harf, baştaki ve sondaki harf/rakam dışı işaretler atılır
Private Function OzVarKey(ByVal s As String) As String
    Dim k As String
    ' Eksik değer işaretleri (n/a, -, ERROR...) birleştirilmez (tarayıcıda zaten boş sayılır)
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
    ' Madde işareti, tire, para ve matematik işaretleri harf değildir (tarayıcıdaki \p{L} ve \p{N} gibi)
    If (a >= 161 And a <= 191 And InStr("|170|178|179|181|185|186|188|189|190|", "|" & a & "|") = 0) Or a = 215 Or a = 247 Then OzVarAlnum = False
    If (a >= 8208 And a <= 8303) Or (a >= 8352 And a <= 8399) Or a = 8470 Or a = 8482 Or (a >= 8592 And a <= 9311) Or (a >= 9472 And a <= 10101) Then OzVarAlnum = False
End Function

' Türkçe kurala göre küçük harf (I → ı, İ → i)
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

' a, b'den iyi bir doğru yazım mı (tarayıcıdaki sıralama: düzgün harf, Türkçe karakter, sıklık; eşitlikte önce görülen)
Private Function OzVarBetter(ByVal a As String, ByVal na As Long, ByVal b As String, ByVal nb As Long) As Boolean
    If OzVarMixed(a) <> OzVarMixed(b) Then
        OzVarBetter = (OzVarMixed(a) > OzVarMixed(b))
    ElseIf OzVarTr(a) <> OzVarTr(b) Then
        OzVarBetter = (OzVarTr(a) > OzVarTr(b))
    Else
        OzVarBetter = (na > nb)
    End If
End Function

' ---------- Giriş ----------
Public Sub X_YoneticiOzeti()
    OzBuild
    On Error Resume Next
    Application.StatusBar = False
    Err.Clear
End Sub

' Büyük listede (50 bin satır ~1,5 dk) Excel donmuş görünmesin: her adım durum çubuğunda yazar
Private Sub OzBuild()
    Dim s As String, ans As Long, mz As Long, mzEx As String, nv As Long, nvEx As String, nvNotes As String, manual As Boolean, ln As Variant, nt As Long, ntEx As String, asked As Boolean
    On Error GoTo Fail
    ' Özet sayfasının üstünde basılırsa: o sayfa korumalı ve veri değil. Excel'in İngilizce hatası yerine
    ' kaynak veri sayfasına geçmeyi öner (Excel denemesi, 7 Aralık).
    If Not OzFromSummary() Then Exit Sub
    DnReset
    ' Her ay ya da şube ayrı sayfadaysa birlikte
    If Not DnSheets() Then Exit Sub
    ' Rapor biçimindeki sayfa (iki satır başlık, birleşik hücre, yan yana aylar) önce düz tabloya çevrilir
    ListProgress T2("1/4: tablo okunuyor, toplamlar denetleniyor…", "1/4: reading the table, checking totals…")
    If Not OzDuz() Then Exit Sub
    ListProgress T2("2/4: sütunlar tanınıyor…", "2/4: recognising the columns…")
    If Not ProfileActive() Then Exit Sub
    ' Metin olarak yazılmış sayılar (754.000,00 TL): ETOPLA bunları 0 sayar
    nt = OzTxtScan(False, ntEx)
    If nt > 0 Then
        If AskYesUI(T2(nt & " hücrede sayı ya da tarih metin olarak yazılmış (ör. " & ntEx & "). Excel bunları toplayamaz, özet eksik çıkar." & vbCrLf & vbCrLf & "Sayfanın kopyasında gerçek sayıya çevireyim mi? Senin sayfana dokunulmaz.", nt & " cells hold numbers or dates as text (e.g. " & ntEx & "). Excel cannot add them up, so the summary would be short." & vbCrLf & vbCrLf & "Convert them in a copy of the sheet? Your sheet is not touched.")) Then
            OzCopySheet
            nt = OzTxtScan(True, ntEx)
            ln = mPBad
            If Not ProfileActive() Then Exit Sub
            ' Sayıya çevrilen kod olabilecek sütunun notu (150.100.200) ikinci okumada kaybolmasın
            For mz = 1 To mPN
                If Len(mPBad(mz)) = 0 And mPKind(mz) = K_NUM Then mPBad(mz) = ln(mz)
            Next mz
        End If
    End If
    ListProgress T2("3/4: ölçü ve kırılımlar seçiliyor…", "3/4: choosing measures and breakdowns…")
    oForceCount = False
    oSemNote = ""
    oAsked = False
    OzRoles ""
    If oMain = 0 And oProf <> "liste" Then oProf = "liste"
    ' Emin değilse özeti kurmadan önce sor; cevap "şöyle okudu" onayının yerine geçer (iki pencere üst üste açılmaz)
    If Len(oConfWhy) > 0 Then
        If Not OzAskMain() Then Exit Sub
        asked = True
        oAsked = True
    End If
    mz = OzMojScan(False, mzEx)
    nv = OzVarScan(False, nvEx, nvNotes)
    Do
        s = "Program bu veriyi şöyle okudu:" & vbCrLf & OzRolesText() & vbCrLf & vbCrLf
        If mz > 0 Then s = s & mz & T2(" hücrede bozuk Türkçe karakter var; özet kurulurken onarılır. Örnek: ", " cells have broken Turkish characters; they are repaired when the summary is built. Example: ") & mzEx & vbCrLf & vbCrLf
        ' Excel denemesi (7 Aralık): "Ic Anadolu", "iç anadolu", sonda boşluklu yazım ayrı bölge sayılıyordu
        If nv > 0 Then s = s & nv & T2(" hücrede aynı değer farklı yazılmış; özet kurulurken birleştirilir. Örnek: ", " cells spell the same value differently; they are merged when the summary is built. Example: ") & nvEx & vbCrLf & vbCrLf
        If mz + nv > 0 And InStr(mPWs.Name, T2(" (temiz)", " (clean)")) = 0 And InStr(mPWs.Name, T2(" (düz)", " (tidy)")) = 0 Then s = s & T2("Senin sayfana dokunulmaz; düzeltmeler sayfanın ""(temiz)"" adlı kopyasına yazılır.", "Your sheet is not touched; the fixes go into a copy of it named ""(clean)"".") & vbCrLf & vbCrLf
        s = s & "Evet: özeti kur" & vbCrLf & "Hayır: düzelteyim"
        If asked Then ans = 1 Else ans = AskThree(s)
        If ans = 1 Then Exit Do
        If ans <> 2 Then Exit Sub
        If Not OzFix() Then Exit Sub
        manual = True
    Loop
    ListProgress T2("4/4: özet kuruluyor…", "4/4: building the summary…")
    If mz + nv > 0 Then OzCopySheet
    If mz > 0 Then mz = OzMojScan(True, mzEx)
    If mz > 0 Or nv > 0 Then
        nv = OzVarScan(True, nvEx, nvNotes)
        ' Temizlenen veriyle roller yeniden okunur (tarayıcı da temiz veriden okur); elle düzeltildiyse kullanıcının seçimi korunur
        If Not manual Then
            If ProfileActive() Then OzRoles oProf
        End If
    End If
    If mz > 0 Then OzNoteAdd mz & T2(" hücrede bozuk Türkçe karakter onarıldı. Örnek: ", " cells had broken Turkish characters repaired. Example: ") & mzEx
    For Each ln In Split(nvNotes, vbLf)
        If Len(ln) > 0 Then OzNoteAdd CStr(ln)
    Next ln
    If Len(mDzErr) > 0 Then OzNoteAdd mDzErr
    For mz = 1 To mPN
        If Len(mPBad(mz)) > 0 Then OzNoteAdd mPNames(mz) & ": " & mPBad(mz)
    Next mz
    If mDnOk > 0 And mDnBad = 0 Then OzNoteAdd DnSummary()
    If oAsked And oMain > 0 Then
        OzNoteAdd T2("Ana sayıyı sen seçtin: " & mPNames(oMain) & IIf(oAgg = "mean", " ortalaması", " toplamı") & ".", "You chose the main number: " & IIf(oAgg = "mean", "average", "sum") & " of " & mPNames(oMain) & ".")
    ElseIf oAsked Then
        OzNoteAdd T2("Ana sayı yok: yalnız kayıtlar sayıldı (senin seçimin).", "No main number: records were counted (your choice).")
    End If
    If oKnown And Not oAsked And oMain > 0 Then OzNoteAdd T2("Ana sayı: " & mPNames(oMain) & IIf(oAgg = "mean", " ortalaması", " toplamı") & " (bu sütun adı için daha önce böyle seçmiştin).", "Main number: " & IIf(oAgg = "mean", "average", "sum") & " of " & mPNames(oMain) & " (you chose this for this column name before).")
    If oInd Then
        OzNoteAdd T2("Bu tabloda her satır ayrı bir gösterge; birbiriyle toplanmaz. Gösterilen: " & oCurV & ". Ötekini süzgeçten seç.", "Each row in this table is a separate indicator; they are not added together. Showing: " & oCurV & ". Pick another in the filter.")
    ElseIf oCur > 0 Then
        OzNoteAdd T2("Farklı para birimleri toplanmaz; özet " & oCurV & " satırlarıyla kuruldu. Ötekini " & mPNames(oCur) & " süzgecinden seç.", "Different currencies are not added together; the summary is built from the " & oCurV & " rows. Pick another in the " & mPNames(oCur) & " filter.")
    End If
    OzBuildSheet
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub

' Sayı/tarih sütunlarında metin olarak duran değerler. fixIt ise gerçek sayıya ya da tarihe çevrilir.
Private Function OzTxtScan(ByVal fixIt As Boolean, ByRef ex As String) As Long
    Dim c As Long, i As Long, v As Variant, s As String, dec As String, vC As Long, vD As Long, aD As Long, vt As String, cel As Object, p As Variant, dOrd As String, one() As Variant, pct As Boolean, sk(0 To 11) As Long, j As Long
    ex = ""
    For c = 1 To mPN
        If mPKind(c) = K_NUM Or mPKind(c) = K_DATE Then
            v = OzCol(c)
            vC = 0
            vD = 0
            aD = 0
            For j = 0 To 11
                sk(j) = 0
            Next j
            ReDim one(1 To UBound(v), 1 To 1)
            For i = 1 To UBound(v)
                If Not IsError(v(i)) Then one(i, 1) = v(i)
                If VarType(v(i)) = vbString Then
                    vt = DecimalVote(CStr(v(i)))
                    If vt = "," Then vC = vC + 1
                    If vt = "." Then vD = vD + 1
                    If vt = "?." Then aD = aD + 1
                    If LooksNumeric(CStr(v(i))) Then SepTally CStr(v(i)), sk
                End If
            Next i
            If vC > vD Or (vC = vD And aD > 0) Then dec = "," Else dec = "."
            If SepRule(sk, dec, False) = "C" Then dec = OtherSep(dec)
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

' Düzeltmeler kullanıcının sayfasına değil, yanındaki kopyaya yazılır. Zaten bizim kurduğumuz sayfaysa kopya gerekmez.
Private Sub OzCopySheet()
    Dim ws As Object, nm As String, ad As String
    If InStr(mPWs.Name, T2(" (temiz)", " (clean)")) > 0 Or InStr(mPWs.Name, T2(" (düz)", " (tidy)")) > 0 Then Exit Sub
    Set ws = mPWs
    nm = DzSheetName(ws.Parent, ws.Name, T2(" (temiz)", " (clean)"))
    ad = ActiveCell.Address
    ws.Copy After:=ws
    ws.Parent.Worksheets(ws.Index + 1).Name = nm
    ws.Parent.Worksheets(nm).Activate
    ws.Parent.Worksheets(nm).Range(ad).Select
    Set mPWs = ws.Parent.Worksheets(nm)
End Sub

' Satırları göster ve PDF komutları için sayfaya gizli bilgi (AN:AQ): veri sayfası, satırlar, tarih ve süzgeç hücreleri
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

' Tek sayfa çıktı: yatay A4, bir sayfaya sığdır, altbilgide kaynak ve tarih
' Girdi adları (tarayıcı çıktısıyla aynı): formüllerde $C$5 yerine Donem_Basi okunur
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
        a(5) = "$C$7": n(5) = T2("Hedef", "Target")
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

' Hücre adresini ada çevirir; önünde harf ya da _ (başka sütun/ad), arkasında rakam (başka satır) varsa dokunmaz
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

' Özet cümlesi uzun tek formül olmasın (tarayıcı çıktısıyla aynı): üst düzey & yerlerinden ~400 karakterlik
' parçalara bölünür, parçalar AJ sütununda, B3 onları birleştirir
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
        mOS.Cells(3 + k, 35).Value = "'" & T2("Cümle parçası ", "Sentence part ") & k
        mOS.Cells(3 + k, 35).Font.Color = RGB(102, 117, 127)
        mOS.Cells(3 + k, 36).Formula = "=" & parts(k)
        b = b & IIf(Len(b) > 0, "&", "") & "$AJ$" & (3 + k)
    Next k
    mOS.Range("B3").Formula = "=" & b
Done:
    Err.Clear
End Sub

' Hesap sütunları (AA:AQ) ve grafik yardımcıları (BH:DF) gruplanıp gizlenir, sayfa şifresiz korunur;
' yalnız sarı hücreler (dönem, hedef, süzgeç) yazılabilir (tarayıcı çıktısıyla aynı)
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
    ' Başlık kullanıcınındır: B1'e kendi başlığını yazabilir
    mOS.Range("B1").Locked = False
    mOS.Protect DrawingObjects:=False, Contents:=True, Scenarios:=True, AllowFormattingColumns:=True, AllowFormattingRows:=True
    Err.Clear
End Sub

Private Sub OzPageSetup()
    Dim co As Object, son As Long
    On Error Resume Next
    ' Tek grafikli özette 55 satırın yarısı boş kalıyor, sayfa küçülüyordu (Excel denemesi, 22 Aralık 2026)
    son = 20
    For Each co In mOS.ChartObjects
        If co.BottomRightCell.Row > son Then son = co.BottomRightCell.Row
    Next co
    son = son + 1
    If son > 55 Then son = 55
    If mOS.ChartObjects.Count = 0 Then son = 55
    Application.PrintCommunication = False
    With mOS.PageSetup
        .PrintArea = "$A$1:$R$" & son
        .Orientation = 2
        .Zoom = False
        .FitToPagesWide = 1
        .FitToPagesTall = 1
        .LeftMargin = Application.InchesToPoints(0.4)
        .RightMargin = Application.InchesToPoints(0.4)
        .TopMargin = Application.InchesToPoints(0.5)
        .BottomMargin = Application.InchesToPoints(0.6)
        .LeftFooter = "&8Otopano · " & T2("Kaynak", "Source") & ": " & Replace(mPWs.Name, "&", "&&")
        .RightFooter = "&8&D"
    End With
    Application.PrintCommunication = True
    Err.Clear
End Sub

' Önceki rapor: aynı sütun yapısı için son özet kayıt defterinde tutulur (tarih, dönem, ana sayı)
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
        s = "Geçen sefer (" & s & "): " & IIf(Len(CStr(p(1))) > 0, CStr(p(1)) & " için ", "") & CStr(p(2)) & " " & CStr(p(3)) & ". Şimdi: " & IIf(Len(per) > 0, per & " için ", "") & txt & chg & "."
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

' Hücre değeri tarih mi (Excel Date döndürür, formül sonucu sayı olabilir)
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

' Etkin sayfa bir özet sayfasıysa kaynak veri sayfasına geçilir; geçilemezse anlaşılır uyarı verilir.
' Döndürdüğü değer: özet kurmaya devam edilsin mi.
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
        Say T2("Bu sayfa Otopano'nun yönetici özeti; korumalı ve veri içermiyor. Özeti kurmak için veri sayfasına geçip Otomatik tasarla'ya yeniden bas.", "This sheet is an Otopano executive summary; it is protected and holds no data. Go to the data sheet and press Auto design again.")
        Exit Function
    End If
    If Not AskYesUI(T2("Bu sayfa Otopano'nun yönetici özeti; korumalı ve veri içermiyor." & vbCrLf & "Özet """ & src & """ sayfasındaki veriden kurulur. O sayfaya geçip özeti yeniden kurayım mı?", "This sheet is an Otopano executive summary; it is protected and holds no data." & vbCrLf & "The summary is built from the data on """ & src & """. Go there and rebuild the summary?")) Then Exit Function
    ws.Activate
    OzFromSummary = True
End Function

' Etkin sayfa bir Otopano özeti mi
Private Function OzIsSheet(ByVal ws As Object) As Boolean
    On Error Resume Next
    OzIsSheet = (CStr(ws.Range("AN1").Value) = "OTOPANO_OZ")
    Err.Clear
End Function

' Özetin dayandığı satırlar: veri sayfasında özet dönemine ve sarı süzgeçlere göre otomatik süzgeç
Public Sub X_OzetSatirlar()
    Dim os As Object, ws As Object, rng As Object, hdr As Long, lastR As Long, c1 As Long, c2 As Long, dc As Long, k As Long, fc As Long, v As Variant, d1 As Double, d2 As Double, n As Long, md As String
    On Error GoTo Fail
    Set os = ActiveSheet
    If Not OzIsSheet(os) Then
        Say T2("Önce bir özet sayfası aç (Otopano > Özet > Otomatik tasarla ile kurulan sayfa).", "Open a summary sheet first (one built with Otopano > Summary > Auto design).")
        Exit Sub
    End If
    Set ws = os.Parent.Worksheets(CStr(os.Range("AO1").Value))
    hdr = CLng(os.Range("AO2").Value)
    lastR = CLng(os.Range("AP2").Value)
    c1 = CLng(os.Range("AO3").Value)
    c2 = CLng(os.Range("AP3").Value)
    ' Özet kurulduktan sonra eklenen satırlar da süzülsün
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
    Say T2("Özetin dayandığı " & n & " satır süzüldü (" & ws.Name & " sayfası). Süzgeci kaldırmak için Veri > Temizle.", n & " rows behind the summary are filtered (" & ws.Name & " sheet). To remove the filter: Data > Clear.")
    Exit Sub
Fail:
    Oops
End Sub

' Özet sayfasını tek sayfalık PDF olarak kaydeder
Public Sub X_OzetPdf()
    Dim os As Object, f As Variant, base As String
    On Error GoTo Fail
    Set os = ActiveSheet
    If Not OzIsSheet(os) Then
        Say T2("Önce bir özet sayfası aç (Otopano > Özet > Otomatik tasarla ile kurulan sayfa).", "Open a summary sheet first (one built with Otopano > Summary > Auto design).")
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

' Özet sayfasını kurar (otomatik ya da şablondan)
Private Sub OzBuildSheet()
    On Error GoTo Fail
    OzFindTotals
    Application.ScreenUpdating = False
    Set mOS = NewReport("Yönetici özeti")
    mOzNmN = 0
    mOzLastNm = ""
    mOzNoNm = False
    mOS.Cells.Font.Size = 11
    mOS.Columns("A").ColumnWidth = 2
    If Len(oTplName) > 0 Then
        mOS.Range("B1").Value = "'" & oTplName
    Else
        mOS.Range("B1").Value = "'" & IIf(oProf = "stok", "Durum özeti", "Yönetici özeti")
    End If
    mOS.Range("B1").Font.Size = 20
    mOS.Range("B1").Font.Bold = True
    mOS.Range("B1").Font.Color = RGB(31, 45, 58)
    If Len(oTplName) > 0 Then
        mOS.Range("B2").Value = "'Şablon: " & oTplName & oTplInfo & ". Kaynak: " & mPWs.Name
    Else
        mOS.Range("B2").Value = "'" & T2("Kaynak: ", "Source: ") & mPWs.Name & " · " & OzRolesText() & IIf(Len(oNotes) > 0, ". " & oNotes, "")
    End If
    mOS.Range("B2").Font.Color = RGB(102, 117, 127)
    mOS.Range("B2").Font.Size = 10
    mOzAlertRow = 14
    mOS.Range("B13").Value = "'Dikkat edilecekler"
    mOS.Range("B13").Font.Bold = True
    mOS.Range("B13").Font.Size = 12
    mOS.Range("B13").Font.Color = RGB(31, 45, 58)
    If oNOut > 0 Then
        ' $B$4: Hariç / Dahil seçimi; formüller bu hücreye bakar
        mOS.Range("B4").Value = "'" & T2("Hariç", "Excluded")
        mOS.Range("B4").Interior.Color = RGB(255, 247, 214)
        ' Gerçek Excel'de OzLockUp renge bakarak bu hücreyi açmadı (3 Aralık denemesi); açıkça açılır
        mOS.Range("B4").Locked = False
        mOS.Range("AQ10").Value = "'" & T2("Hariç", "Excluded")
        mOS.Range("AQ11").Value = "'" & OzOutIn()
        On Error Resume Next
        mOS.Range("B4").Validation.Delete
        mOS.Range("B4").Validation.Add Type:=3, AlertStyle:=1, Formula1:="=$AQ$10:$AQ$11"
        Err.Clear
        On Error GoTo Fail
        mOS.Range("C4").Value = "'" & IIf(oNSkip > 0, oNSkip & T2(" ara toplam satırı (Toplam, Genel toplam) hesaba katılmadı. ", " subtotal rows (Total, Grand total) were left out. "), "") & OzOutNote() & T2(" Katmak için soldaki sarı hücreyi Dahil yap.", " To include them, set the yellow cell on the left to Included.")
        ' Not uzun: K4'teki süzgeç notuyla çakışmasın diye C4:J4 birleşik ve kaydırmalı
        With mOS.Range("C4:J4")
            .Merge
            .WrapText = True
            .VerticalAlignment = -4160
            .Font.Size = 9
        End With
        mOS.Rows(4).RowHeight = 36
    ElseIf oNSkip > 0 Then
        mOS.Range("B4").Value = "'" & oNSkip & " ara toplam satırı (Toplam, Genel toplam) hesaba katılmadı."
    End If
    mOzDrill = ""
    Select Case oProf
        Case "stok": OzStok
        Case "zaman": OzZaman
        Case Else: OzListe
    End Select
    If mOzAlertRow = 14 Then
        mOS.Range("C14").Value = "'Eşiği aşan bir durum yok."
    End If
    With mOS.Range("B3:P3")
        .Merge
        .WrapText = True
        .VerticalAlignment = -4160
        .Font.Size = 13
    End With
    mOS.Rows(3).RowHeight = 54
    ' Kart satırları iki satırlık yazıya yer açar; dönem etiketleri kaydırılır
    mOS.Rows(5).RowHeight = 30
    mOS.Range("B5:I5").WrapText = True
    mOS.Range("B5:I5").VerticalAlignment = -4108
    mOS.Range("B5,D5,F5,H5,K5,N5,Q5").Font.Size = 9
    mOS.Range("K5,N5,Q5").WrapText = True
    mOS.Range("K5:S5").VerticalAlignment = -4108
    mOS.Rows(6).RowHeight = 20
    mOS.Rows(7).RowHeight = 22
    mOS.Rows(8).RowHeight = 28
    mOS.Rows(9).RowHeight = 18
    mOS.Rows(10).RowHeight = 30
    mOS.Rows(11).RowHeight = 30
    mOS.Rows(13).RowHeight = 28
    mOS.Rows(12).RowHeight = 26
    With mOS.Range("B2:P2")
        .Merge
        .WrapText = True
        .VerticalAlignment = -4160
    End With
    mOS.Rows(2).RowHeight = 30
    ' Sütunlar tarayıcı çıktısıyla aynı ende: tarih yazılınca Excel sütunu kendiliğinden genişletip kartları farklı boya getiriyordu
    mOS.Range("B:R").ColumnWidth = 12
    OzTableLook
    OzInputNames
    OzLeadSplit
    OzMeta
    OzPageSetup
    OzMemLine
    OzLockUp
    mOS.Activate
    On Error Resume Next
    Application.ActiveWindow.DisplayGridlines = False
    Err.Clear
    On Error GoTo Fail
    mOS.Range("A1").Select
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub

' ---------- Hareket verisi ----------
' Dönem başına yazılmış tarihlerin tanesi: yıl, çeyrek ya da ay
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
    ElseIf q And nA >= 3 And (nM > 2 Or InStr(mPWs.Name, T2(" (düz)", " (tidy)")) > 0) Then
        OzFloor = "quarter"
    ElseIf span > 3000 Then
        OzFloor = "quarter"
    Else
        OzFloor = "month"
    End If
End Function
Private Function OzMonthName(ByVal m As Long) As String
    OzMonthName = Split(T2("Ocak,Şubat,Mart,Nisan,Mayıs,Haziran,Temmuz,Ağustos,Eylül,Ekim,Kasım,Aralık", "January,February,March,April,May,June,July,August,September,October,November,December"), ",")(m - 1)
End Function
Private Sub OzZaman()
    Dim dv As Variant, mv As Variant, tv As Variant, i As Long, x As Double, y As Double, mn As Double, mx As Double, nNum As Long, stamped As Boolean, g As String
    Dim ps() As Double, nP As Long, cur As Double, e As Long, pIdx As Long, cmpWord As String, tol As Double, gap As Long, k As Long, j As Long
    Dim dRef As String, mRef As String, tRef As String, curC As String, prevC As String, nm As String, f As String, card As Long, note As String, curB As String, prevB As String
    Dim manX As Boolean, hs As String, rw As String, sfx As String, tidy As Boolean, hasP As Boolean, ytd0 As Long
    Dim sigThin As Boolean, sigCalm As Boolean, sigBand As Double, sigRow As Boolean, sigN1 As Long, sigN2 As Long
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
        mOS.Range("B4").Value = "'" & OzNm(oDate) & " sütunu tarih olarak okunamadı (metin olabilir). Özet tarihsiz kuruldu; önce Tarih: düzelt komutunu dene."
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
    ' Tarihler hep dönem başıysa veri o tanede toplanmıştır: aylık tablo haftaya bölünmez
    If stamped And mx > mn Then g = OzFloor(dv, mx - mn)
    tidy = (InStr(mPWs.Name, T2(" (düz)", " (tidy)")) > 0)
    ' Yan yana haftalardan çevrilen tablo: bütün tarihler pazartesi
    If tidy And Not stamped Then
        stamped = True
        For i = 1 To oRows
            If OzNum(dv(i), x) Then
                If Weekday(CDate(Int(x)), 2) <> 1 Then stamped = False
            End If
        Next i
        If stamped And mx > mn Then g = "week"
    End If
    cur = OzPStart(mn, g)
    Do While cur <= mx And nP < 1500
        ' Rapordan çevrilen tabloda hiç yazmayan dönem sıfır değil, yoktur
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
        gap = -1
        If g = "week" Then gap = OzWeekGap(dv, mn, mx, ps(e))
        If (gap < 0 And OzPNext(ps(e), g) - 1 - mx > tol) Or gap > 0 Then
            note = "Son dönem henüz tamamlanmadığı için özet bir önceki dönem üzerinden."
            e = e - 1
        End If
    End If
    ' Son dönemlerde ana ölçü hiç yazılmamışsa (yalnız tarih girilmiş) özet, değer olan son dönemden
    If oMain > 0 And e > 1 Then
        mv = OzCol(oMain)
        k = 0
        For i = 1 To oRows
            If Not oSkip(i) Then
                If OzNum(dv(i), x) And OzNum(mv(i), y) Then
                    For j = e To k + 1 Step -1
                        If x >= ps(j) Then
                            k = j
                            Exit For
                        End If
                    Next j
                End If
            End If
            If k = e Then Exit For
        Next i
        If k > 0 And k < e Then
            note = T2("Son dönemde " & OzNm(oMain) & " yazılmamış; özet, değer olan son dönem üzerinden.", "The latest period has no " & OzNm(oMain) & "; the summary uses the last period that has one.")
            e = k
        End If
    End If
    ' Geçen yılın aynı dönemi tarihten bulunur: arada olmayan dönemler sırayı kaydırmaz
    If g = "month" Or g = "quarter" Then
        For i = 1 To e
            If ps(i) = CDbl(DateSerial(Year(CDate(ps(e))) - 1, Month(CDate(ps(e))), 1)) Then pIdx = i
        Next i
    End If
    If pIdx > 0 Then
        cmpWord = IIf(g = "quarter", T2("Geçen yılın aynı çeyreğine", "the same quarter last year"), T2("Geçen yılın aynı ayına", "the same month last year"))
    ElseIf e > 1 Then
        pIdx = e - 1
        If g = "year" Then
            cmpWord = T2("Önceki yıla", "the previous year")
        ElseIf g = "quarter" Then
            cmpWord = T2("Önceki çeyreğe", "the previous quarter")
        ElseIf g = "month" Then
            cmpWord = T2("Önceki aya", "the previous month")
        ElseIf g = "week" Then
            cmpWord = T2("Önceki haftaya", "the previous week")
        Else
            cmpWord = T2("Önceki güne", "the previous day")
        End If
    End If
    ' Bu değişim verinin kendi olağan oynamasından büyük mü? (tarayıcıdaki ozModelZaman > sig ile aynı kural)
    sigThin = False
    sigCalm = False
    If pIdx > 0 Then OzSwing dv, ps, e, pIdx, g, (tidy Or (stamped And (g = "month" Or g = "quarter" Or g = "year"))), sigThin, sigCalm, sigBand, sigRow, sigN1, sigN2
    ' Dönem başına kayıt çok azsa kıyas hiç kurulmaz
    If sigThin Then pIdx = 0
    dRef = OzSrc(oDate)
    If oMain > 0 Then mRef = OzSrc(oMain)
    If oTgt > 0 Then tRef = OzSrc(oTgt)
    If oMain > 0 Then nm = mPNames(oMain) Else nm = "Kayıt sayısı"
    ' Dönem girişleri
    mOzDrill = "per"
    mOS.Range("B5").Value = "'Dönem başı"
    mOS.Range("C5").Value = CDate(ps(e))
    mOS.Range("D5").Value = "'" & T2("Dönem sonu (hariç)", "Period end (excl.)")
    mOS.Range("E5").Formula = OzNextF("$C$5", g)
    mOS.Range("F5").Value = "'" & T2("Kıyas başı", "Compare start")
    If pIdx > 0 Then mOS.Range("G5").Value = CDate(ps(pIdx))
    mOS.Range("H5").Value = "'" & T2("Kıyas sonu (hariç)", "Compare end (excl.)")
    mOS.Range("I5").Formula = OzNextF("$G$5", g)
    mOS.Range("C5").NumberFormat = OzDF()
    mOS.Range("E5").NumberFormat = OzDF()
    mOS.Range("G5").NumberFormat = OzDF()
    mOS.Range("I5").NumberFormat = OzDF()
    mOS.Range("C5").Interior.Color = RGB(255, 247, 214)
    mOS.Range("G5").Interior.Color = RGB(255, 247, 214)
    mOS.Range("B6").Value = "'" & T2("Sarı hücreleri değiştirince sayfa yeniden hesaplanır. ", "Change the yellow cells and the page recalculates. ") & note
    mOS.Range("B6").Font.Color = RGB(102, 117, 127)
    OzFilters
    curB = PerCrit(dRef, "$C$5", "$E$5")
    prevB = PerCrit(dRef, "$G$5", "$I$5")
    curC = curB & OzFS(0)
    prevC = prevB & OzFS(0)
    ' Yardımcı hücreler (AA:AB)
    mOS.Range("AA4").Value = "'Hesap"
    mOS.Range("AA5").Value = "'Bu dönem"
    mOS.Range("AB5").Formula = "=" & ValF(mRef, oAgg, curC)
    mOS.Range("AA6").Value = "'Kıyas dönemi"
    If pIdx > 0 Then
        mOS.Range("AB6").Formula = "=" & ValF(mRef, oAgg, prevC)
    Else
        mOS.Range("AB6").Value = 0
    End If
    mOS.Range("AA7").Value = "'Plan"
    ' Plan sütunu yoksa elle hedef: sarı hücre
    manX = (oTgt = 0 And oMain > 0 And oAgg = "sum")
    If oTgt > 0 Then
        mOS.Range("AB7").Formula = "=SUMIFS(" & tRef & "," & curC & ")"
    ElseIf manX Then
        mOS.Range("AB7").Formula = "=N($C$7)"
        mOS.Range("B7").Value = "'" & T2("Hedef", "Target")
        mOS.Range("C7").Interior.Color = RGB(255, 247, 214)
        mOS.Range("C7").NumberFormat = "#,##0"
        mOS.Range("D7").Value = "'" & T2("isteğe bağlı", "optional")
        mOS.Range("D7").Font.Color = RGB(102, 117, 127)
    Else
        mOS.Range("AB7").Value = 0
    End If
    hs = T2("Hesap: ", "Calc: ")
    rw = T2(" satır", " rows")
    mOS.Range("AA8").Value = "'Yılbaşından beri"
    mOS.Range("AB8").Formula = "=" & ValF(mRef, oAgg, PerCrit(dRef, "DATE(YEAR($C$5),1,1)", "$E$5") & OzFS(0))
    mOS.Range("AA9").Value = "'Geçen yıl aynı dönem"
    mOS.Range("AB9").Formula = "=" & ValF(mRef, oAgg, PerCrit(dRef, "DATE(YEAR($C$5)-1,1,1)", "EDATE($E$5,-12)") & OzFS(0))
    ' Kartlar
    card = 1
    OzCard card, nm & IIf(oAgg = "mean", " (ortalama)", ""), "=" & OzFD("$C$5", g), "=$AB$5", "#,##0", IIf(pIdx > 0, OzDelta("$AB$5", "$AB$6", OzVS(cmpWord)), "")
    sfx = ""
    If oMain > 0 Then
        If oAgg = "mean" Then
            sfx = T2(", " & OzQ(nm) & " ortalaması", ", average of " & OzQ(nm))
        Else
            sfx = T2(", " & OzQ(nm) & " toplamı", ", sum of " & OzQ(nm))
        End If
    End If
    OzCalc card, "=""" & hs & """&COUNTIFS(" & curC & ")&""" & rw & sfx & """"
    For k = 1 To oNR
        If card < 5 Then
            card = card + 1
            j = 15 + (k - 1) * 4
            mOS.Cells(j, 27).Value = "'" & oRLab(k) & " (pay, bu dönem)"
            mOS.Cells(j, 28).Formula = "=SUMIFS(" & OzSrc(oRNum(k)) & "," & curC & ")"
            mOS.Cells(j + 1, 27).Value = "'" & oRLab(k) & " (payda, bu dönem)"
            mOS.Cells(j + 1, 28).Formula = "=SUMIFS(" & OzSrc(oRDen(k)) & "," & curC & ")"
            mOS.Cells(j, 29).Formula = "=IF(N(" & OA(j + 1, 28) & ")=0,0," & OA(j, 28) & "/" & OA(j + 1, 28) & ")"
            If pIdx > 0 Then
                mOS.Cells(j + 2, 27).Value = "'" & oRLab(k) & " (pay, kıyas)"
                mOS.Cells(j + 2, 28).Formula = "=SUMIFS(" & OzSrc(oRNum(k)) & "," & prevC & ")"
                mOS.Cells(j + 3, 27).Value = "'" & oRLab(k) & " (payda, kıyas)"
                mOS.Cells(j + 3, 28).Formula = "=SUMIFS(" & OzSrc(oRDen(k)) & "," & prevC & ")"
                mOS.Cells(j + 1, 29).Formula = "=IF(N(" & OA(j + 3, 28) & ")=0,0," & OA(j + 2, 28) & "/" & OA(j + 3, 28) & ")"
            End If
            If oRPct(k) Then
                OzCard card, oRLab(k), "=" & OzFD("$C$5", g), "=" & OA(j, 29), "0.00%", IIf(pIdx > 0, "=IF(N(" & OA(j + 1, 29) & ")=0,"""",IF(" & OA(j, 29) & ">=" & OA(j + 1, 29) & ",""▲ "",""▼ "")&FIXED(ABS(" & OA(j, 29) & "-" & OA(j + 1, 29) & ")*100,2)&""" & T2(" puan ", " pts ") & OzVS(cmpWord) & """)", "")
            Else
                OzCard card, oRLab(k), "=" & OzFD("$C$5", g), "=" & OA(j, 29), "#,##0.00", IIf(pIdx > 0, OzDelta(OA(j, 29), OA(j + 1, 29), OzVS(cmpWord)), "")
            End If
            OzCalc card, "=""" & hs & OzQ(mPNames(oRNum(k))) & T2(" toplamı ÷ ", " sum ÷ ") & OzQ(mPNames(oRDen(k))) & T2(" toplamı, ", " sum, ") & """&COUNTIFS(" & curC & ")&""" & rw & """"
        End If
    Next k
    If oTgt > 0 And card < 5 Then
        card = card + 1
        OzCalc card, hs & OzQ(nm) & T2(" toplamı ÷ ", " sum ÷ ") & OzQ(mPNames(oTgt)) & T2(" toplamı", " sum")
        OzCard card, nm & " / " & mPNames(oTgt), "=" & OzFD("$C$5", g), "=IF(N($AB$7)=0,"""",$AB$5/$AB$7)", "0.0%", "=IF(N($AB$7)=0,"""",""" & T2(Replace(mPNames(oTgt), """", "") & " ile fark ", "Gap to " & Replace(mPNames(oTgt), """", "") & " ") & """&" & OzFSN("$AB$5-$AB$7") & ")"
    End If
    ytd0 = 1
    If tidy Then
        For i = e To 1 Step -1
            If Year(CDate(ps(i))) = Year(CDate(ps(e))) Then ytd0 = Month(CDate(IIf(mn > ps(i), mn, ps(i))))
        Next i
    End If
    If oAgg = "sum" And g <> "day" And g <> "year" And card < 5 Then
        card = card + 1
        OzCalc card, "=""" & hs & """&COUNTIFS(" & PerCrit(dRef, "DATE(YEAR($C$5),1,1)", "$E$5") & OzFS(0) & ")&""" & rw & IIf(oMain > 0, T2(", " & OzQ(nm) & " toplamı", ", sum of " & OzQ(nm)), "") & """"
        OzCard card, "Yılbaşından beri", "=""" & OzMonthName(ytd0) & " – ""&" & OzFD("$C$5", "month"), "=$AB$8", "#,##0", IIf(mn <= CDbl(DateSerial(Year(CDate(ps(e))) - 1, 1, 1)), OzDelta("$AB$8", "$AB$9", T2("geçen yılın aynı dönemine göre", "vs the same period last year")), "")
    End If
    For k = 1 To oNX
        If card < 5 Then
            card = card + 1
            mOS.Cells(5 + 4 + k, 27).Value = "'" & mPNames(oExtra(k))
            mOS.Cells(5 + 4 + k, 28).Formula = "=" & ValF(OzSrc(oExtra(k)), oXAgg(k), curC)
            mOS.Cells(5 + 6 + k, 27).Value = "'" & mPNames(oExtra(k)) & T2(" kıyas", " comparison")
            If pIdx > 0 Then mOS.Cells(5 + 6 + k, 28).Formula = "=" & ValF(OzSrc(oExtra(k)), oXAgg(k), prevC)
            OzCard card, mPNames(oExtra(k)) & IIf(oXAgg(k) = "mean", " (ortalama)", ""), "=" & OzFD("$C$5", g), "=" & OA(9 + k, 28), OzNF(oExtra(k), oXAgg(k)), IIf(pIdx > 0, OzDelta(OA(9 + k, 28), OA(11 + k, 28), OzVS(cmpWord)), "")
            If oXAgg(k) = "mean" Then
                OzCalc card, "=""" & hs & """&COUNTIFS(" & curC & ")&""" & rw & T2(", " & OzQ(mPNames(oExtra(k))) & " ortalaması", ", average of " & OzQ(mPNames(oExtra(k)))) & """"
            Else
                OzCalc card, "=""" & hs & """&COUNTIFS(" & curC & ")&""" & rw & T2(", " & OzQ(mPNames(oExtra(k))) & " toplamı", ", sum of " & OzQ(mPNames(oExtra(k)))) & """"
            End If
        End If
    Next k
    ' Elle hedef kartı en sonda: yer varsa (diğer kartları itmesin)
    If manX And card < 5 Then
        card = card + 1
        OzCard card, nm & " / " & T2("Hedef", "Target"), "=IF($AB$7<>0," & OzFD("$C$5", g) & ","""")", "=IF(N($AB$7)=0,"""",$AB$5/$AB$7)", "0.0%", "=IF(N($AB$7)=0,"""",IF($AB$5<$AB$7,""" & T2("Hedefe kalan ", "Left to target ") & """&" & OzFN("($AB$7-$AB$5)") & ",""" & T2("Hedefin üstünde ", "Above target by ") & """&" & OzFN("($AB$5-$AB$7)") & "))"
        OzCalc card, "=IF($AB$7<>0,""" & hs & OzQ(nm) & T2(" toplamı ÷ sarı Hedef hücresi", " sum ÷ the yellow Target cell") & ""","""")"
        OzCardWhen card, nm & " / " & T2("Hedef", "Target")
    End If
    ' Eğilim tablosu (son 24 dönem)
    Dim r0 As Long, first As Long, nT As Long
    r0 = 57
    first = e - 23
    If first < 1 Then first = 1
    mOS.Cells(r0 - 1, 13).Value = "'Eğilim"
    mOS.Cells(r0 - 1, 13).Font.Bold = True
    mOS.Cells(r0, 13).Value = "'Dönem"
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
    mOS.Cells(r0, 16).Value = "'" & T2("Etiket", "Label")
    c0 = 1
    If nT > 13 Then c0 = nT - 12
    Set y2 = Nothing
    If oTgt > 0 Then Set y2 = mOS.Range(mOS.Cells(r0 + c0, 15), mOS.Cells(r0 + nT, 15))
    OzChart 4, 20, 2, 36, 9, IIf(g = "year", "Yıllık ", IIf(g = "quarter", "Çeyreklik ", IIf(g = "month", "Aylık ", IIf(g = "week", "Haftalık ", "Günlük ")))) & nm, mOS.Range(mOS.Cells(r0 + c0, 16), mOS.Cells(r0 + nT, 16)), mOS.Range(mOS.Cells(r0 + c0, 14), mOS.Cells(r0 + nT, 14)), y2, OzNm(oTgt)
    ' Ne değişti
    Dim lead As String, nK As Long
    lead = "=" & OzFD("$C$5", g) & "&"": " & Replace(nm, """", "") & " ""&" & OzFN("$AB$5")
    If pIdx <= 0 Then
        lead = lead & "&"". """
        ' Kurulduğu andaki veriye göre yazılır (süzgeç değişince yeniden hesaplanmaz)
        If sigThin Then lead = lead & "&""" & T2("Bu dönemde " & sigN1 & ", kıyas döneminde " & sigN2 & " kayıt var; karşılaştırma için az. ", "There are " & sigN1 & " records in this period and " & sigN2 & " in the comparison period; too few to compare. ") & """"
    ElseIf OtoEN() Then
        lead = lead & "&IF(N($AB$6)=0,"". "","", ""&" & OzFP("ABS($AB$5/$AB$6-1)", False) & "&IF($AB$5>=$AB$6,"" higher"","" lower"")&"" than " & cmpWord & ". "")"
    Else
        lead = lead & "&IF(N($AB$6)=0,"". "","", " & LCase$(cmpWord) & " göre ""&" & OzFP("ABS($AB$5/$AB$6-1)", False) & "&IF($AB$5>=$AB$6,"" yüksek. "","" düşük. ""))"
    End If
    If sigCalm Then lead = lead & "&""" & T2("Bu, verinin olağan oynaması içinde (dönemden döneme ±" & Mid$(OzTxtPct1(sigBand), 2) & IIf(sigRow, ", dönem başına kayıt az", "") & "). ", "This is within the data's usual swing (±" & Mid$(OzTxtPct1(sigBand), 2) & " from period to period" & IIf(sigRow, ", few records per period", "") & "). ") & """"
    If oTgt > 0 Then lead = lead & "&IF(N($AB$7)=0,"""",""" & Replace(nm & " / " & mPNames(oTgt), """", "") & T2(" ", ": ") & """&" & OzFP("$AB$5/$AB$7", False) & "&"". "")"
    If manX Then lead = lead & "&IF(N($AB$7)=0,"""",""" & T2("Hedef ", "Target ") & """&" & OzFN("$AB$7") & "&""" & T2("; ulaşılan ", "; reached ") & """&" & OzFP("$AB$5/$AB$7", False) & "&IF($AB$5<$AB$7,""" & T2(", kalan ", ", ") & """&" & OzFN("($AB$7-$AB$5)") & "&""" & T2(". ", " to go. ") & """,""" & T2(", hedef aşıldı. ", ", target exceeded. ") & """))"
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
            lead = lead & "&""" & IIf(oAgg = "sum", T2("Değişimin en büyük kaynağı ", "Biggest source of change: "), T2("En çok değişen ", "Changed most: ")) & """&INDEX($K$58:$K$" & 57 + nK & ",MATCH(MAX($L$58:$L$" & 57 + nK & "),$L$58:$L$" & 57 + nK & ",0))&"" (""&" & OzFSN("INDEX($F$58:$F$" & 57 + nK & ",MATCH(MAX($L$58:$L$" & 57 + nK & "),$L$58:$L$" & 57 + nK & ",0))") & "&"")."""
        End If
    End If
    If oInd Then OzIndTable mRef, curB, IIf(pIdx > 0, prevB, "")
    mOS.Range("B3").Formula = lead
    ' Kırılımlar
    mBrkDv = dv
    mBrkLo = ps(e)
    mBrkHi = OzPNext(ps(e), g)
    For k = 1 To IIf(oND > 2, 2, oND)
        OzBreak k, oDims(k), mRef, oAgg, curB & OzFS(oDims(k)), IIf(pIdx > 0, prevB & OzFS(oDims(k)), ""), 37, 2 + (k - 1) * 7, 52, 9 + (k - 1) * 7, 17 + (k - 1) * 5
    Next k
    mBrkLo = 0
    mBrkHi = 0
End Sub

' Üçüncü kırılımda etkisi büyük (toplamın %5'i) en çok dört değişim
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
            aT(nA) = nm(b) & " (" & mPNames(d3) & "): " & IIf(x < 0, T2("Belirgin düşüş", "Marked fall"), T2("Belirgin artış", "Marked rise")) & ". " & cw & IIf(q >= 0, "+", "−") & OzTxtC(Abs(q)) & " (" & OzTxtPct1(x) & ")"
            aW(nA) = 1 + IIf(Abs(q) / Abs(tot) > 0.9, 0.9, Abs(q) / Abs(tot))
        End If
        a(3, b) = -1
    Next t
End Sub

' Kıyas sözü (uyarı metninde)
' Değişim verinin olağan oynamasına göre tartılır (25 Aralık 2026). Yeterli dönem varsa oynama dönemlerden ölçülür
' (değişimlerin kendi ortancasından sapması: düzenli büyüyen seri oynak sayılmaz); "az kayıt" kararı satırlardan verilir.
' Satırı zaten özet olan tabloda (stampedJ) satırdan ölçülmez. Aykırı satır süzgecine bakılmaz; kurulduğu andaki veriyle hesaplanır.
Private Sub OzSwing(ByRef dv As Variant, ByRef ps() As Double, ByVal e As Long, ByVal pIdx As Long, ByVal g As String, ByVal stampedJ As Boolean, ByRef thin As Boolean, ByRef calm As Boolean, ByRef band As Double, ByRef byRow As Boolean, ByRef n1 As Long, ByRef n2 As Long)
    Dim mv As Variant, i As Long, j As Long, k As Long, x As Double, y As Double, sm() As Double, cn() As Long, sv() As Double, has() As Boolean
    Dim rs() As Double, nR As Long, ch As Double, per As Double, hasPer As Boolean, row As Double, hasRow As Boolean
    Dim n As Long, s1 As Double, s2 As Double, mean As Double, cv2 As Double, m As Double, dv2() As Double
    If e < 2 Then Exit Sub
    If oMain > 0 Then mv = OzCol(oMain)
    ReDim sm(1 To e)
    ReDim cn(1 To e)
    ReDim sv(1 To e)
    ReDim has(1 To e)
    For i = 1 To oRows
        If Not oSkip(i) Then
            If OzNum(dv(i), x) Then
                k = 0
                For j = e To 1 Step -1
                    If x >= ps(j) Then
                        k = j
                        Exit For
                    End If
                Next j
                ' e'den sonraki (tamamlanmamış) dönemin satırları sayılmaz
                If k = e Then
                    If x >= OzPNext(ps(e), g) Then k = 0
                End If
                If k > 0 Then
                    If oMain > 0 Then
                        If OzNum(mv(i), y) Then
                            sm(k) = sm(k) + y
                            cn(k) = cn(k) + 1
                            If k = e Or k = pIdx Then
                                n = n + 1
                                s1 = s1 + y
                                s2 = s2 + y * y
                            End If
                        End If
                    Else
                        sm(k) = sm(k) + 1
                        cn(k) = cn(k) + 1
                        If k = e Or k = pIdx Then
                            n = n + 1
                            s1 = s1 + 1
                            s2 = s2 + 1
                        End If
                    End If
                End If
            End If
        End If
    Next i
    For k = 1 To e
        If oAgg = "mean" Then
            If cn(k) > 0 Then
                sv(k) = sm(k) / cn(k)
                has(k) = True
            End If
        Else
            sv(k) = sm(k)
            has(k) = True
        End If
    Next k
    If Not has(e) Or Not has(pIdx) Then Exit Sub
    If sv(pIdx) = 0 Then Exit Sub
    ch = sv(e) / sv(pIdx) - 1
    n1 = cn(e)
    n2 = cn(pIdx)
    ' Önceki değişimler (son değişim hariç)
    ReDim rs(1 To e)
    For k = 2 To e - 1
        If has(k - 1) And has(k) Then
            If sv(k - 1) <> 0 Then
                nR = nR + 1
                rs(nR) = sv(k) / sv(k - 1) - 1
            End If
        End If
    Next k
    If nR >= 4 Then
        m = OzMedian(rs, nR)
        ReDim dv2(1 To nR)
        For k = 1 To nR
            dv2(k) = Abs(rs(k) - m)
        Next k
        per = 1.4826 * OzMedian(dv2, nR)
        hasPer = True
    End If
    If Not stampedJ And n1 > 0 And n2 > 0 And n >= 2 Then
        mean = s1 / n
        If mean <> 0 Then
            cv2 = (s2 / n - mean * mean) / (mean * mean)
            If cv2 < 0 Then cv2 = 0
        End If
        If oAgg = "mean" Then row = Sqr(cv2 * (1 / n1 + 1 / n2)) Else row = Sqr((1 + cv2) * (1 / n1 + 1 / n2))
        hasRow = True
    End If
    If Not hasPer And Not hasRow Then Exit Sub
    If hasPer Then
        band = per
        byRow = False
    Else
        band = row
        byRow = True
    End If
    If hasRow Then
        If row >= 0.5 And Abs(ch) <= 2 * row Then thin = True
    End If
    If Not thin And band > 0 And Abs(ch) <= band Then calm = True
End Sub

Private Function OzMedian(ByRef a() As Double, ByVal n As Long) As Double
    Dim t() As Double, i As Long, j As Long, x As Double, h As Long
    ReDim t(1 To n)
    For i = 1 To n
        t(i) = a(i)
    Next i
    For i = 2 To n
        x = t(i)
        j = i - 1
        Do While j >= 1
            If t(j) <= x Then Exit Do
            t(j + 1) = t(j)
            j = j - 1
        Loop
        t(j + 1) = x
    Next i
    h = n \ 2
    If n Mod 2 = 1 Then OzMedian = t(h + 1) Else OzMedian = (t(h) + t(h + 1)) / 2
End Function

Private Function OzCmpWord(ByVal g As String, ByVal pCur As Double, ByVal pPrev As Double) As String
    If (g = "month" Or g = "quarter") And pPrev = CDbl(DateSerial(Year(CDate(pCur)) - 1, Month(CDate(pCur)), 1)) Then
        OzCmpWord = T2("Geçen yılın aynı dönemine göre ", "vs the same period last year ")
    ElseIf g = "year" Then
        OzCmpWord = T2("Önceki yıla göre ", "vs the previous year ")
    ElseIf g = "quarter" Then
        OzCmpWord = T2("Önceki çeyreğe göre ", "vs the previous quarter ")
    ElseIf g = "month" Then
        OzCmpWord = T2("Önceki aya göre ", "vs the previous month ")
    ElseIf g = "week" Then
        OzCmpWord = T2("Önceki haftaya göre ", "vs the previous week ")
    Else
        OzCmpWord = T2("Önceki güne göre ", "vs the previous day ")
    End If
End Function
' Kısa sayı: 141,3 bin / 27 bin / 9.371 (tarayıcıyla aynı yazım)
Private Function OzTxtC(ByVal x As Double) As String
    Dim s As String, u As String
    If Abs(x) >= 1000000# Then
        s = Format$(x / 1000000#, "#,##0.0")
        u = T2(" Mn", "M")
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
    OzTxtPct1 = IIf(x >= 0, "+", "−") & T2("%" & s, s & "%")
End Function

' Grubun kendi geçmişine göre dikkat çeken durumu: kaydı kesilen, üst üste düşen/artan, son dönemlerin en düşüğü/yükseği.
' Önemsiz gruplar (toplamın %3'ünden az) yazılmaz; her grup için yalnız en önemli durum.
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
                    If Len(OzKey(v2(i))) = 0 Then key = "" Else key = key & " · " & OzKey(v2(i))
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
            u = T2("haftadır", "weeks")
            uG = T2("haftanın", "weeks")
        Case "month"
            u = T2("aydır", "months")
            uG = T2("ayın", "months")
        Case "quarter"
            u = T2("çeyrektir", "quarters")
            uG = T2("çeyreğin", "quarters")
        Case "year"
            u = T2("yıldır", "years")
            uG = T2("yılın", "years")
        Case Else
            u = T2("gündür", "days")
            uG = T2("günün", "days")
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
                t = T2("Bu dönem hiç kayıt yok. Önceki dönemlerin ortalaması ", "No records this period. Average of earlier periods ") & OzTxtC(avg)
                w = 4
            ElseIf OzRun(a, k, n, -1) Then
                If cur / a(n - 3, k) <= 0.85 Then
                    t = T2("3 " & u & " düşüyor. ", "Falling for 3 " & u & ". ") & OzTxtC(a(n - 3, k)) & " " & ChrW$(8594) & " " & OzTxtC(cur) & " (" & OzTxtPct1(cur / a(n - 3, k) - 1) & ")"
                    w = 3
                End If
            End If
            If Len(t) = 0 And cur > 0 And cur <= 0.8 * avg And cur <= lo Then
                t = T2("Son " & n & " " & uG & " en düşüğü. Ortalama ", "Lowest in " & n & " " & uG & ". Average ") & OzTxtC(avg) & T2(", şimdi ", ", now ") & OzTxtC(cur)
                w = 2.5
            End If
            If Len(t) = 0 Then
                If OzRun(a, k, n, 1) Then
                    If cur / a(n - 3, k) >= 1.2 Then
                        t = T2("3 " & u & " artıyor. ", "Rising for 3 " & u & ". ") & OzTxtC(a(n - 3, k)) & " " & ChrW$(8594) & " " & OzTxtC(cur) & " (" & OzTxtPct1(cur / a(n - 3, k) - 1) & ")"
                        w = 2
                    End If
                End If
            End If
            If Len(t) = 0 And avg > 0 And cur >= 1.25 * avg And cur >= hi Then
                t = T2("Son " & n & " " & uG & " en yükseği. Ortalama ", "Highest in " & n & " " & uG & ". Average ") & OzTxtC(avg) & T2(", şimdi ", ", now ") & OzTxtC(cur)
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
' Son üç adım aynı yönde mi (dr = 1 artış, -1 düşüş)
Private Function OzRun(ByRef a() As Double, ByVal k As Long, ByVal n As Long, ByVal dr As Long) As Boolean
    If a(n - 3, k) <= 0 Then Exit Function
    OzRun = ((a(n, k) - a(n - 1, k)) * dr > 0 And (a(n - 1, k) - a(n - 2, k)) * dr > 0 And (a(n - 2, k) - a(n - 3, k)) * dr > 0)
End Function

' Kırılım çiftlerinde bu dönem ve kıyas; |fark|a göre sıralı yazılır, en büyük 7'si grafiğe
' Bütün göstergeler: tek göstergeye bakarken ötekiler kaybolmasın
Private Sub OzIndTable(ByVal mRef As String, ByVal curC As String, ByVal prevC As String)
    Dim v As Variant, i As Long, n As Long, keys As Object, r0 As Long, rr As Long, crit As String, s As String
    r0 = 57
    mOS.Cells(r0 - 1, 2).Value = "'" & T2("Bütün göstergeler: bu dönem ve kıyas dönemi", "All indicators: this period and the comparison period")
    mOS.Cells(r0 - 1, 2).Font.Bold = True
    mOS.Cells(r0, 2).Value = "'" & mPNames(oCur)
    mOS.Cells(r0, 4).Value = "'Bu dönem"
    mOS.Cells(r0, 5).Value = "'Kıyas"
    mOS.Cells(r0, 6).Value = "'Fark"
    mOS.Cells(r0, 7).Value = "'Değişim"
    mOS.Range(mOS.Cells(r0, 2), mOS.Cells(r0, 7)).Font.Bold = True
    Set keys = NewSet()
    v = OzCol(oCur)
    For i = 1 To oRows
        s = OzKey(v(i))
        If Len(s) > 0 And n < 60 Then
            If IndexGet(keys, s) = 0 Then
                n = n + 1
                IndexPut keys, s, n
                rr = r0 + n
                mOS.Cells(rr, 2).Value = "'" & s
                crit = "," & CatCrit(OzSrc(oCur), OA(rr, 2))
                mOS.Cells(rr, 4).Formula = "=IF(COUNTIFS(" & curC & crit & ")=0,""""," & ValF(mRef, oAgg, curC & crit) & ")"
                If Len(prevC) > 0 Then
                    mOS.Cells(rr, 5).Formula = "=IF(COUNTIFS(" & prevC & crit & ")=0,""""," & ValF(mRef, oAgg, prevC & crit) & ")"
                    mOS.Cells(rr, 6).Formula = "=IF(OR(" & OA(rr, 4) & "=""""," & OA(rr, 5) & "=""""),""""," & OA(rr, 4) & "-" & OA(rr, 5) & ")"
                    mOS.Cells(rr, 7).Formula = "=IF(OR(" & OA(rr, 4) & "="""",N(" & OA(rr, 5) & ")=0),""""," & OA(rr, 6) & "/ABS(" & OA(rr, 5) & "))"
                End If
            End If
        End If
    Next i
    ' Oranlar ile büyük tutarlar aynı tabloda: küçük sayının ondalığı görünür
    mOS.Range(mOS.Cells(r0 + 1, 4), mOS.Cells(r0 + n, 6)).NumberFormat = "[>=100]#,##0;[<=-100]-#,##0;0.0##"
    mOS.Range(mOS.Cells(r0 + 1, 7), mOS.Cells(r0 + n, 7)).NumberFormat = "+0.0%;-0.0%;0.0%"
End Sub
Private Function OzChangeTable(ByRef dv As Variant, ByVal pCur As Double, ByVal pPrev As Double, ByVal g As String, ByVal curC As String, ByVal prevC As String, ByVal mRef As String, ByVal tRef As String, ByVal e As Long, ByRef ps() As Double) As Long
    Dim d1 As Long, d2 As Long, v1 As Variant, v2 As Variant, mv As Variant, tv As Variant, keys As Object, kName() As String, k1() As String, k2() As String, nowV() As Double, prevV() As Double, nowN() As Long, prevN() As Long, t3() As Double, a3() As Double
    Dim i As Long, n As Long, key As String, idx As Long, x As Double, p As Double, y As Double, ord() As Long, j As Long, tmp As Long, r As Long, r0 As Long, last3 As Double, rr As Long, nShow As Long, crit As String, c As Long, q As Double, k As Long, has2 As Boolean
    ' HTML'deki gibi: 30'dan az farklı değerli kırılımlar; ikisinin çarpımı 60'ı geçmezse birlikte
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
                If d2 > 0 Then key = key & " · " & OzKey(v2(i))
                ' Eksik ikinci kırılım değeri birleşime girmez (tarayıcıdaki gibi)
                ' VBA And/Or iki yanı da hesaplar: ikinci kırılım yokken v2(i) gerçek Excel'de 13 (Type mismatch) verir
                has2 = True
                If d2 > 0 Then has2 = (Len(OzKey(v2(i))) > 0)
                If Len(OzKey(v1(i))) > 0 And has2 Then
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
    ' Uyarılar: "Ne değişti" grafiğinin söylemediğini söyler (tarayıcıdaki ozWatch ile aynı kural ve metin)
    Dim aT() As String, aW() As Double, nA As Long, tot As Double, told As String, cw As String, d3 As Long, nB As Long
    ReDim aT(1 To 400)
    ReDim aW(1 To 400)
    If oAgg = "sum" Then OzWatch dv, v1, v2, mv, d1, d2, g, e, ps, aT, aW, nA, told
    For i = 1 To UBound(nowV)
        tot = tot + nowV(i)
    Next i
    If tot = 0 Then tot = 1
    cw = OzCmpWord(g, pCur, pPrev)
    ' Grafikte olmayan bir kırılım varsa (ör. ürün) büyük değişimler oradan yazılır; yoksa grafikteki gruplar tekrarlanır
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
                aT(nA) = kName(j) & ": " & IIf(x < 0, T2("Belirgin düşüş", "Marked fall"), T2("Belirgin artış", "Marked rise")) & ". " & cw & IIf(q >= 0, "+", "−") & OzTxtC(Abs(q)) & " (" & OzTxtPct1(x) & ")"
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
                    aT(nA) = kName(j) & ": " & T2("Son üç dönemde " & mPNames(oTgt) & " ile arada fark. ", "Gap to " & mPNames(oTgt) & " over the last three periods. ") & mPNames(oMain) & " / " & mPNames(oTgt) & ": " & Mid$(OzTxtPct1(x), 2)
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
    ' Tablo: B..L, satır 58'den
    r0 = 57
    mOS.Cells(r0 - 1, 2).Value = "'Ne değişti? Bu dönem ile kıyas dönemi arasındaki fark"
    mOS.Cells(r0 - 1, 2).Font.Bold = True
    mOS.Cells(r0, 2).Value = "'" & mPNames(d1)
    If d2 > 0 Then mOS.Cells(r0, 3).Value = "'" & mPNames(d2)
    mOS.Cells(r0, 4).Value = "'Bu dönem"
    mOS.Cells(r0, 5).Value = "'Kıyas"
    mOS.Cells(r0, 6).Value = "'Fark"
    mOS.Cells(r0, 7).Value = "'Değişim"
    If oTgt > 0 Then
        mOS.Cells(r0, 8).Value = "'" & mPNames(oTgt)
        mOS.Cells(r0, 9).Value = "'Oran"
    End If
    mOS.Cells(r0, 11).Value = "'Etiket"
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
            mOS.Cells(rr, 11).Formula = "=" & OA(rr, 2) & "&"" · ""&" & OA(rr, 3)
        Else
            mOS.Cells(rr, 11).Formula = "=" & OA(rr, 2)
        End If
        ' Toplam artarken "en büyük kaynak" düşen bir grup olamaz: değişimle ters yöndekiler sona
        If oAgg = "sum" Then
            mOS.Cells(rr, 12).Formula = "=ABS(" & OA(rr, 6) & ")*IF(" & OA(rr, 6) & "*(N($AB$5)-N($AB$6))<0,0.000001,1)"
        Else
            mOS.Cells(rr, 12).Formula = "=ABS(" & OA(rr, 6) & ")"
        End If
    Next i
    mOS.Range(mOS.Cells(r0 + 1, 4), mOS.Cells(r0 + n, 6)).NumberFormat = "#,##0"
    mOS.Range(mOS.Cells(r0 + 1, 8), mOS.Cells(r0 + n, 8)).NumberFormat = "#,##0"
    mOS.Range(mOS.Cells(r0 + 1, 7), mOS.Cells(r0 + n, 7)).NumberFormat = "+0.0%;-0.0%;0.0%"
    mOS.Range(mOS.Cells(r0 + 1, 9), mOS.Cells(r0 + n, 9)).NumberFormat = "0.0%"
    mOS.Range(mOS.Cells(r0, 11), mOS.Cells(r0 + n, 12)).Font.Color = RGB(150, 150, 150)
    nShow = n
    If nShow > 7 Then nShow = 7
    oFark = True
    OzDivergeColors OzChart(57, 20, 10, 36, 17, "Ne değişti? (kıyas dönemine göre fark)", mOS.Range(mOS.Cells(r0 + 1, 11), mOS.Cells(r0 + nShow, 11)), mOS.Range(mOS.Cells(r0 + 1, 6), mOS.Cells(r0 + nShow, 6)), Nothing, ""), oLow
    OzChangeTable = n
End Function

' Bir kırılımın tablosu ve çubuk grafiği; anahtarlar bu dönemin büyüklüğüne göre ilk 8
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
    ' Sıra: bu dönemin değeri (grafikte görünen), eşitse tüm kayıtlar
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
    mOS.Cells(r0, tc + 1).Value = "'Değer"
    If Len(prevC) > 0 Then
        mOS.Cells(r0, tc + 2).Value = "'Kıyas"
        mOS.Cells(r0, tc + 3).Value = "'Değişim"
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
        ttl = T2(mPNames(dc) & " bazında kayıt sayısı", "Records by " & mPNames(dc))
    ElseIf agg = "mean" Then
        ttl = T2(mPNames(dc) & " bazında ortalama " & mPNames(oMain), "Average " & mPNames(oMain) & " by " & mPNames(dc))
    Else
        ttl = T2(mPNames(dc) & " bazında " & mPNames(oMain), mPNames(oMain) & " by " & mPNames(dc))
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
    OzMinMaxF = "=""" & T2("En düşük – en yüksek ", "Lowest – highest ") & """&" & OzFN("MIN(" & r & ")") & "&"" – ""&" & OzFN("MAX(" & r & ")")
End Function
Private Sub OzListe()
    Dim mRef As String, nm As String, card As Long, k As Long, firstRef As String, lead As String, mv As Variant, xs() As Double, n As Long, i As Long, x As Double, q1 As Double, q3 As Double, kk As Double, lab As Variant, c As Long
    If oMain > 0 Then
        mRef = OzSrc(oMain)
        nm = mPNames(oMain)
    End If
    firstRef = OzSrc(1)
    mOS.Range("AA5").Value = "'Kayıt"
    OzFilters
    If Len(OzFS(0)) = 0 Then
        mOS.Range("AB5").Formula = "=ROWS(" & firstRef & ")"
    Else
        mOS.Range("AB5").Formula = "=COUNTIFS(" & Mid$(OzFS(0), 2) & ")"
    End If
    card = 1
    OzCard card, T2("Kayıt", "Records"), T2("Tablodaki satır", "Rows in the table"), "=$AB$5", "#,##0", ""
    OzCalc card, T2("Hesap: süzgeçlerden geçen satır sayısı", "Calc: number of rows that pass the filters")
    lead = "=FIXED($AB$5,0)&""" & T2(" kayıt. ", " records. ") & """"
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
            OzCard card, nm, T2("Ortalama", "Average"), "=$AB$10", OzNF(oMain, "mean"), IIf(OzNonAdd(oMain), OzMinMaxF(mRef), "=""" & T2("Toplam ", "Total ") & """&" & OzFN("$AB$6"))
        Else
            OzCard card, nm, T2("Toplam", "Total"), "=$AB$6", OzNF(oMain, "sum"), "=""" & T2("Ortalama ", "Average ") & """&" & OzFN("$AB$10")
        End If
        If oAgg = "mean" Then
            OzCalc card, "=""" & T2("Hesap: ", "Calc: ") & """&FIXED($AB$5,0)&""" & T2(" satırın " & OzQ(nm) & " ortalaması", " rows, average of " & OzQ(nm)) & """"
        Else
            OzCalc card, "=""" & T2("Hesap: ", "Calc: ") & """&FIXED($AB$5,0)&""" & T2(" satırın " & OzQ(nm) & " toplamı", " rows, sum of " & OzQ(nm)) & """"
        End If
        lead = lead & "&""" & Replace(nm, """", "") & T2(" ortalaması ", " average ") & """&" & OzFN("$AB$10") & IIf(OzNonAdd(oMain), "", "&""" & T2(", toplamı ", ", total ") & """&" & OzFN("$AB$6")) & "&"". """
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
                OzCard card, mPNames(oExtra(k)), T2("Ortalama", "Average"), "=" & OA(10 + k, 28), OzNF(oExtra(k), "mean"), IIf(OzNonAdd(oExtra(k)), OzMinMaxF(OzSrc(oExtra(k))), "=""" & T2("Toplam ", "Total ") & """&" & OzFN(OA(6 + k, 28)))
            Else
                OzCard card, mPNames(oExtra(k)), T2("Toplam", "Total"), "=" & OA(6 + k, 28), OzNF(oExtra(k), "sum"), "=""" & T2("Ortalama ", "Average ") & """&" & OzFN(OA(10 + k, 28))
            End If
        End If
    Next k
    For k = 1 To IIf(oND > 2, 2, oND)
        OzBreak k, oDims(k), mRef, oAgg, OzFS(oDims(k)), "", 20 + (k - 1) * 0, 2 + (k - 1) * 8, 36, 9 + (k - 1) * 8, 2 + (k - 1) * 6
    Next k
    If oND > 0 Then
        If oAgg = "mean" Then
            lead = lead & "&""" & T2("En yüksek ortalama", "Highest average") & " (" & Replace(mPNames(oDims(1)), """", "") & "): ""&$B$58&"" (""&" & OzFN("$C$58") & "&"")."""
        ElseIf oMain > 0 Then
            mOS.Range("AA9").Value = "'" & T2(nm & " toplam (" & mPNames(oDims(1)) & " süzgeci hariç)", nm & " total (excluding the " & mPNames(oDims(1)) & " filter)")
            If Len(OzFS(oDims(1))) = 0 Then
                mOS.Range("AB9").Formula = "=SUM(" & mRef & ")"
            Else
                mOS.Range("AB9").Formula = "=SUMIFS(" & mRef & OzFS(oDims(1)) & ")"
            End If
            lead = lead & "&""" & T2("En büyük ", "Largest ") & Replace(mPNames(oDims(1)), """", "") & ": ""&$B$58&IF(N($AB$9)=0,""."","" (" & T2("toplamın ", "") & """&" & OzFP("$C$58/$AB$9", False) & "&""" & T2(" kadarı).", " of the total).") & """)"
        Else
            lead = lead & "&""" & T2("En büyük ", "Largest ") & Replace(mPNames(oDims(1)), """", "") & ": ""&$B$58&"" (""&FIXED($C$58,0)&""" & T2(" kayıt).", " records).") & """"
        End If
    End If
    mOS.Range("B3").Formula = lead
    ' Uç değerler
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
                        If c <= 4 Then OzAlert OzKey(lab(i)) & ": uç değer, " & nm & " " & OzTxtNum(x), "uyari"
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
        vn = OzNm(oQty) & " × " & OzNm(oPrice)
    Else
        vn = OzNm(oQty)
    End If
    vn = Replace(vn, """", "")
    qn = Replace(OzNm(oQty), """", "")
    M = "1"
    ' Dönemli kayıt: son sayım tarihi
    If oSeries Then
        dRef = OzSrc(oDate)
        dv = OzCol(oDate)
        mx = -1E+300
        prv = -1E+300
        oTimed = False
        For i = 1 To oRows
            If OzNum(dv(i), x) Then
                If x <> Int(x) Then
                    oTimed = True
                    x = Int(x)
                End If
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
        ' Tarihte saat varsa rapor günü karşılaştırılır; yoksa yalnız son dakikanın satırları toplanırdı
        If oTimed Then dRef = "INT(" & dRef & ")"
        mOzDrill = "eq"
        mOS.Range("B5").Value = "'Rapor tarihi"
        mOS.Range("C5").Value = CDate(ds(nD))
        mOS.Range("F5").Value = "'Önceki rapor tarihi"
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
    ' Gün sayımı için referans
    mOS.Range("D5").Value = "'Gün sayımı için tarih"
    If oMove > 0 Then
        mOS.Range("E5").Formula = "=MAX(" & mvRef & ")"
    ElseIf oSeries Then
        mOS.Range("E5").Formula = "=$C$5"
    Else
        mOS.Range("E5").Formula = "=TODAY()"
    End If
    mOS.Range("E5").NumberFormat = OzDF()
    mOS.Range("E5").Interior.Color = RGB(255, 247, 214)
    mOS.Range("B6").Value = "'Sarı hücreleri değiştirirsen kartlar ve cümle yeniden hesaplanır. Dikkat listesi, ABC ve kalem listesi komut yeniden çalıştırılınca güncellenir." & IIf(oVal = 0 And oPrice > 0, " Değer = " & OzNm(oQty) & " × " & OzNm(oPrice) & ".", "")
    mOS.Range("B6").Font.Color = RGB(102, 117, 127)
    Dim qPos As String
    If Len(qRef) > 0 Then qPos = "*(" & qRef & ">0)" Else qPos = ""
    If oClosed > 0 Then
        Dim cv As Variant
        For Each cv In Split(oClosedV, "|")
            qPos = qPos & "*(" & OzSrc(oClosed) & "<>""" & Replace(CStr(cv), """", """""") & """)"
        Next cv
    End If
    mOS.Range("AA5").Value = "'Toplam " & vn
    mOS.Range("AB5").Formula = "=SUMPRODUCT(" & M & "*" & VE & ")"
    mOS.Range("AA6").Value = "'Satır (kalem)"
    If Len(qRef) > 0 Then
        mOS.Range("AB6").Formula = "=SUMPRODUCT(" & M & "*(" & qRef & "<>""""))"
        mOS.Range("AA7").Value = "'" & qn & " sıfır veya altı"
        mOS.Range("AB7").Formula = "=SUMPRODUCT(" & M & "*(" & qRef & "<>"""")*(" & qRef & "<=0))"
    Else
        mOS.Range("AB6").Formula = "=SUMPRODUCT(" & M & "*(" & vRef & "<>""""))"
    End If
    If Len(minRef) > 0 And Len(qRef) > 0 Then
        mOS.Range("AA8").Value = "'Eşik altı"
        mOS.Range("AB8").Formula = "=SUMPRODUCT(" & M & "*(" & qRef & ">0)*(" & minRef & "<>"""")*(" & qRef & "<" & minRef & "))"
        mOS.Range("AA9").Value = "'Eşik altı toplam"
        mOS.Range("AB9").Formula = "=SUMPRODUCT(" & M & "*(" & qRef & ">0)*(" & minRef & "<>"""")*(" & qRef & "<" & minRef & ")*" & VE & ")"
    End If
    If Len(mvRef) > 0 Then
        mOS.Range("AA10").Value = "'180 günden eski toplam"
        mOS.Range("AB10").Formula = "=SUMPRODUCT(" & M & "*(" & mvRef & "<>"""")*(($E$5-" & mvRef & ")>180)" & qPos & "*" & VE & ")"
    End If
    If Len(xRef) > 0 Then
        mOS.Range("AA11").Value = "'İleri tarih 30 gün"
        mOS.Range("AB11").Formula = "=SUMPRODUCT(" & M & "*(" & xRef & "<>"""")*((" & xRef & "-$E$5)<=30)" & qPos & ")"
        mOS.Range("AA12").Value = "'İleri tarih geçmiş"
        mOS.Range("AB12").Formula = "=SUMPRODUCT(" & M & "*(" & xRef & "<>"""")*(" & xRef & "<$E$5)" & qPos & ")"
    End If
    If Len(maxRef) > 0 And Len(qRef) > 0 Then
        mOS.Range("AA13").Value = "'Üst sınır üstü"
        mOS.Range("AB13").Formula = "=SUMPRODUCT(" & M & "*(" & maxRef & "<>"""")*(" & maxRef & ">0)*(" & qRef & ">" & maxRef & "))"
    End If
    If oSeries And nD > 1 Then
        mOS.Range("AA14").Value = "'Önceki rapor toplamı"
        mOS.Range("AB14").Formula = "=SUMPRODUCT((" & dRef & "=$G$5)" & OzFM(0) & "*" & VE & ")"
    End If
    ' Kartlar
    card = 1
    OzCalc card, "=""" & T2("Hesap: ", "Calc: ") & """&FIXED($AB$6,0)&""" & T2(" satırın " & OzQ(vn) & " toplamı", " rows, sum of " & OzQ(vn)) & """"
    OzCard card, T2("Toplam ", "Total ") & vn, IIf(oSeries, "=DAY($C$5)&""" & T2(".", "/") & """&MONTH($C$5)&""" & T2(".", "/") & """&YEAR($C$5)", T2("Tablodaki bütün kalemler", "All items in the table")), "=$AB$5", "#,##0", IIf(oSeries And nD > 1, OzDelta("$AB$5", "$AB$14", T2("önceki rapor tarihine göre", "vs the previous report date")), "")
    card = card + 1
    OzCalc card, T2("Hesap: " & IIf(Len(qRef) > 0, qn, vn) & " dolu satır sayısı", "Calc: rows with " & IIf(Len(qRef) > 0, qn, vn) & " filled")
    OzCard card, T2("Kalem", "Items"), IIf(oItem > 0, T2(OzNm(oItem) & " sayısı", "Count of " & OzNm(oItem)), T2("Satır sayısı", "Row count")), "=$AB$6", "#,##0", IIf(Len(qRef) > 0, "=""" & T2(qn & " sıfır olan ", qn & " at zero: ") & """&$AB$7", "")
    If Len(minRef) > 0 And Len(qRef) > 0 Then
        card = card + 1
        OzCalc card, T2("Hesap: " & qn & " > 0 ve " & qn & " < " & OzNm(oMin) & " olan satırlar", "Calc: rows where 0 < " & qn & " < " & OzNm(oMin))
        OzCard card, OzNm(oQty) & " < " & OzNm(oMin), T2("Kalem sayısı", "Item count"), "=$AB$8", "#,##0", "=""" & T2("Toplam ", "Total ") & vn & " ""&" & OzFN("$AB$9")
    End If
    If Len(mvRef) > 0 Then
        card = card + 1
        OzCalc card, T2("Hesap: " & OzNm(oMove) & ", E5 tarihinden 180 günden eski satırların " & vn & " toplamı", "Calc: sum of " & vn & " where " & OzNm(oMove) & " is over 180 days before E5")
        OzCard card, OzNm(oMove) & T2(" 180 günden eski", " older than 180 days"), T2("Toplam ", "Total ") & vn, "=$AB$10", "#,##0", "=IF(N($AB$5)=0,"""",""" & T2("Toplamın ", "Share of total ") & """&" & OzFP("$AB$10/$AB$5", False) & ")"
    End If
    If Len(xRef) > 0 And card < 5 Then
        card = card + 1
        OzCalc card, T2("Hesap: " & OzNm(oExp) & ", E5 tarihinden en çok 30 gün sonra olan satırlar", "Calc: rows where " & OzNm(oExp) & " is at most 30 days after E5")
        OzCard card, OzNm(oExp) & T2(" 30 gün içinde", " within 30 days"), T2("Kalem sayısı (geçmiş dahil)", "Item count (incl. passed)"), "=$AB$11", "#,##0", "=""" & T2("Geçmiş ", "Passed ") & """&$AB$12"
    End If
    If Len(maxRef) > 0 And Len(qRef) > 0 And card < 5 Then
        card = card + 1
        OzCalc card, T2("Hesap: " & qn & " > " & OzNm(oMax) & " olan satırlar", "Calc: rows where " & qn & " > " & OzNm(oMax))
        OzCard card, OzNm(oQty) & " > " & OzNm(oMax), T2("Kalem sayısı", "Item count"), "=$AB$13", "#,##0", ""
    End If
    ' Cümle
    If OtoEN() Then
        lead = "=" & IIf(oSeries, """As of ""&DAY($C$5)&""/""&MONTH($C$5)&""/""&YEAR($C$5)&"", total " & vn & " """, """Total " & vn & " """) & "&" & OzFN("$AB$5") & "&"", ""&FIXED($AB$6,0)&"" items. """
        If Len(qRef) > 0 Then lead = lead & "&IF($AB$7=0,"""",FIXED($AB$7,0)&"" items have " & qn & " at or below zero. "")"
        If Len(minRef) > 0 And Len(qRef) > 0 Then lead = lead & "&IF($AB$8=0,"""",FIXED($AB$8,0)&"" items have " & qn & " below " & Replace(OzNm(oMin), """", "") & ". "")"
        If Len(mvRef) > 0 Then lead = lead & "&IF(N($AB$5)=0,"""",""For ""&" & OzFP("$AB$10/$AB$5", False) & "&"" of total " & vn & ", " & Replace(OzNm(oMove), """", "") & " is older than 180 days. "")"
        If Len(xRef) > 0 Then lead = lead & "&IF($AB$11=0,"""",FIXED($AB$11,0)&"" items have " & Replace(OzNm(oExp), """", "") & " within 30 days""&IF($AB$12>0,"", ""&FIXED($AB$12,0)&"" already passed."","".""))"
    Else
    lead = "=" & IIf(oSeries, "DAY($C$5)&"".""&MONTH($C$5)&"".""&YEAR($C$5)&"" itibarıyla toplam " & vn & " """, """Toplam " & vn & " """) & "&" & OzFN("$AB$5") & "&"", ""&FIXED($AB$6,0)&"" kalem. """
    If Len(qRef) > 0 Then lead = lead & "&IF($AB$7=0,"""",FIXED($AB$7,0)&"" kalemde " & qn & " sıfır veya altında. "")"
    If Len(minRef) > 0 And Len(qRef) > 0 Then lead = lead & "&IF($AB$8=0,"""",FIXED($AB$8,0)&"" kalemde " & qn & ", " & Replace(OzNm(oMin), """", "") & " değerinin altında. "")"
    If Len(mvRef) > 0 Then lead = lead & "&IF(N($AB$5)=0,"""",""Toplam " & vn & " değerinin ""&" & OzFP("$AB$10/$AB$5", False) & "&"" kadarında " & Replace(OzNm(oMove), """", "") & " 180 günden eski. "")"
    If Len(xRef) > 0 Then lead = lead & "&IF($AB$11=0,"""",FIXED($AB$11,0)&"" kalemde " & Replace(OzNm(oExp), """", "") & " 30 gün içinde""&IF($AB$12>0,"", ""&FIXED($AB$12,0)&"" kalemde geçmiş."","".""))"
    End If
    mOS.Range("B3").Formula = lead
    ' Kırılımlar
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
    mOS.Cells(r0, tc + 1).Value = "'Değer"
    mOS.Cells(r0, tc + 2).Value = "'Pay"
    mOS.Range(mOS.Cells(r0, tc), mOS.Cells(r0, tc + 2)).Font.Bold = True
    For i = 1 To n
        rr = r0 + i
        mOS.Cells(rr, tc).Value = "'" & kName(i)
        mOS.Cells(rr, tc + 1).Formula = "=SUMPRODUCT(" & M & "*(" & OzSrc(dc) & "=" & OA(rr, tc) & ")*" & VE & ")"
        mOS.Cells(rr, tc + 1).NumberFormat = "#,##0"
        mOS.Cells(rr, tc + 2).Formula = "=IF(SUM(" & OA(r0 + 1, tc + 1) & ":" & OA(r0 + n, tc + 1) & ")=0,""""," & OA(rr, tc + 1) & "/SUM(" & OA(r0 + 1, tc + 1) & ":" & OA(r0 + n, tc + 1) & "))"
        mOS.Cells(rr, tc + 2).NumberFormat = "0.0%"
    Next i
    OzChart 57, 20, 2 + (k - 1) * 8, 36, 9 + (k - 1) * 8, mPNames(dc) & " bazında toplam " & vn, mOS.Range(mOS.Cells(r0 + 1, tc), mOS.Cells(r0 + n, tc)), mOS.Range(mOS.Cells(r0 + 1, tc + 1), mOS.Cells(r0 + n, tc + 1)), Nothing, ""
End Sub

Private Sub OzStokTrend(ByRef ds() As Double, ByVal nD As Long, ByVal dRef As String, ByVal VE As String, ByVal vn As String)
    Dim i As Long, r0 As Long, first As Long, n As Long
    r0 = 57
    first = nD - 25
    If first < 1 Then first = 1
    mOS.Cells(r0 - 1, 11).Value = "'Tarihe göre toplam " & vn
    mOS.Cells(r0 - 1, 11).Font.Bold = True
    mOS.Cells(r0, 11).Value = "'Tarih"
    mOS.Cells(r0, 12).Value = "'Toplam"
    For i = first To nD
        n = n + 1
        mOS.Cells(r0 + n, 11).Value = CDate(ds(i))
        mOS.Cells(r0 + n, 11).NumberFormat = OzDF()
        mOS.Cells(r0 + n, 12).Formula = "=SUMPRODUCT((" & dRef & "=" & OA(r0 + n, 11) & ")*" & VE & ")"
        mOS.Cells(r0 + n, 12).NumberFormat = "#,##0"
    Next i
    OzChart 4, 38, 2, 54, 9, "Tarihe göre toplam " & vn, mOS.Range(mOS.Cells(r0 + 1, 11), mOS.Cells(r0 + n, 11)), mOS.Range(mOS.Cells(r0 + 1, 12), mOS.Cells(r0 + n, 12)), Nothing, ""
End Sub

' ABC, dikkat listesi ve riskli kalemler (kurulduğu andaki veri)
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
                If Int(x) > last Then last = Int(x)
            End If
        Next i
    End If
    ' referans gün: sayfadaki E5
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
            If ok Then ok = (Int(x) = last)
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
                    st(i) = st(i) & OzNm(oQty) & " sıfır; "
                End If
            End If
            If oMin > 0 And oQty > 0 Then
                If OzNum(mnv(i), mn) Then
                    If q > 0 And q < mn Then
                        risk(i) = risk(i) + 3
                        st(i) = st(i) & T2(OzNm(oMin) & " altında; ", "below " & OzNm(oMin) & "; ")
                    End If
                End If
            End If
            shut = False
            If oClosed > 0 Then shut = OzIsClosed(OzKey(clv(i)))
            If oExp > 0 And Not shut Then
                If OzNum(xv(i), dt) And (q > 0 Or oQty = 0) Then
                    If dt < ref Then
                        risk(i) = risk(i) + 3
                        st(i) = st(i) & OzNm(oExp) & " geçti; "
                    ElseIf dt - ref <= 30 Then
                        risk(i) = risk(i) + 2
                        st(i) = st(i) & OzNm(oExp) & " 30 gün içinde; "
                    End If
                End If
            End If
            If oMove > 0 And Not shut Then
                If OzNum(mvv(i), dt) And (q > 0 Or oQty = 0) Then
                    If ref - dt > 180 Then
                        risk(i) = risk(i) + 1
                        st(i) = st(i) & OzNm(oMove) & " 180 günden eski; "
                    End If
                End If
            End If
        End If
    Next i
    If n = 0 Then Exit Sub
    ' Değere göre sırala (ABC)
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
        mOS.Cells(r0 - 1, 11).Value = "'ABC sınıfları (büyüklüğe göre: ilk %80 A, sonraki %15 B, kalan C)"
        mOS.Cells(r0 - 1, 11).Font.Bold = True
        If oSeries Then
            mOS.Cells(r0 - 1, 15).Value = "'"
        End If
        mOS.Range(mOS.Cells(r0, 15), mOS.Cells(r0, 18)).Value = Array(T2("Sınıf", "Class"), T2("Kalem", "Items"), T2("Değer", "Value"), T2("Pay", "Share"))
        mOS.Range(mOS.Cells(r0, 15), mOS.Cells(r0, 18)).Font.Bold = True
        For c = 1 To 3
            mOS.Cells(r0 + c, 15).Value = Mid$("ABC", c, 1)
            mOS.Cells(r0 + c, 16).Value = cnt(c)
            mOS.Cells(r0 + c, 17).Value = cv(c)
            mOS.Cells(r0 + c, 17).NumberFormat = "#,##0"
            If tot > 0 Then mOS.Cells(r0 + c, 18).Value = cv(c) / tot
            mOS.Cells(r0 + c, 18).NumberFormat = "0.0%"
        Next c
        mOS.Cells(r0 - 1, 15).Value = "'ABC sınıfları"
        mOS.Cells(r0 - 1, 15).Font.Bold = True
        mOS.Cells(r0 - 1, 11).Value = ""
    End If
    ' Riskli kalemler önce, sonra değere göre
    For j = 1 To n - 1
        For a = j + 1 To n
            If risk(ord(a)) > risk(ord(j)) Then
                tmp = ord(j)
                ord(j) = ord(a)
                ord(a) = tmp
            End If
        Next a
    Next j
    ' Dikkat: her türden önce biri
    For j = 1 To n
        i = ord(j)
        If Len(st(i)) > 0 Then
            firstSt = Split(st(i), ";")(0)
            If InStr(used, "|" & firstSt & "|") = 0 Then
                used = used & "|" & firstSt & "|"
                If oItem > 0 Then lbl = OzKey(iv(i)) Else lbl = "Satır " & i
                used = used & "#" & lbl & "#"
                OzAlert lbl & ": " & firstSt & IIf(oQty > 0, " (" & OzNm(oQty) & " " & Format$(qv(i), "#,##0") & ")", ""), "uyari"
            End If
        End If
    Next j
    For j = 1 To n
        i = ord(j)
        If Len(st(i)) > 0 And mOzAlertRow <= 18 Then
            If oItem > 0 Then lbl = OzKey(iv(i)) Else lbl = "Satır " & i
            If InStr(used, "#" & lbl & "#") = 0 Then
                used = used & "#" & lbl & "#"
                OzAlert lbl & ": " & Left$(st(i), Len(st(i)) - 2), "uyari"
            End If
        End If
    Next j
    ' Kalem listesi
    r0 = 72
    mOS.Cells(r0 - 1, 2).Value = "'Kalem detayı: işaretli kalemler önce (ilk 30)"
    mOS.Cells(r0 - 1, 2).Font.Bold = True
    c = 2
    mOS.Cells(r0, c).Value = "'" & IIf(oItem > 0, OzNm(oItem), "Satır")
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
    mOS.Cells(r0, c).Value = "'Değer"
    c = c + 1
    mOS.Cells(r0, c).Value = "'Sınıf"
    c = c + 1
    mOS.Cells(r0, c).Value = "'Durum"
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

' Dizini değere göre büyükten küçüğe sıralar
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
