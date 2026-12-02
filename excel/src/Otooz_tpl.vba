' ---------- Şablondan kur ----------
' Şablon = sabit düzen + yuvalar. Yuvalar değerden bulunan rollerle dolar; tür kuralı uymayan sütun önerilmez;
' aynı değer sınıfındaki adaylar arasında başlık yalnızca eşitliği bozar. Onaylanan eşleştirme sütun yapısına göre saklanır.
' Tanımlar Otooz_tdef.vba'da (HTML ile ortak oz_tpl.json'dan üretilir).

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

' Yuva alanı: 0 anahtar, 1 ad, 2 İngilizce ad, 3 tür, 4 zorunlu, 5 toplama, 6 ipuçları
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

' Dizi sıralama: büyük toplamdan küçüğe (sel=1) ya da farklı değer sayısına göre (sel=2)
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

' Bir yuvanın k. değer sınıfındaki adaylar; why: neden
Private Function OzTier(ByVal tp As String, ByVal k As Long, ByVal mainC As Long, ByRef a() As Long, ByRef why As String) As Long
    Dim n As Long, c As Long, r As Double, ms As Double
    ReDim a(1 To mPN + 1)
    If mainC > 0 Then ms = oSt(mainC, 2)
    Select Case tp
        Case "date"
            If k = 1 Then
                why = "kayıtların tarihi"
                If tA(1) > 0 Then
                    OzAddC a, n, tA(1)
                ElseIf tA(3) > 0 And tA(2) = 0 Then
                    OzAddC a, n, tA(3)
                End If
            ElseIf k = 2 Then
                why = "başka bir tarih sütunu"
                For c = 1 To mPN
                    If mPKind(c) = K_DATE And c <> tA(2) And mPUniq(c) > 0 Then OzAddC a, n, c
                Next c
                OzSortCols a, n, 2
            End If
        Case "move"
            If k = 1 Then
                why = "kayıt tarihi (yaş hesabı)"
                OzAddC a, n, tA(3)
            End If
        Case "expiry"
            If k = 1 Then
                why = "ileriye uzanan tarihler"
                OzAddC a, n, tA(2)
            End If
        Case "snap"
            If k = 1 And tA(13) = 1 Then
                why = "az sayıda tarih, her tarihte aynı kalemler"
                OzAddC a, n, tA(1)
            End If
        Case "measure"
            If k = 1 Then
                why = "otomatik okumada ana ölçü"
                If tA(4) > 0 Then
                    If Not OzRate(tA(4)) Then OzAddC a, n, tA(4)
                End If
            ElseIf k = 2 Then
                why = "en büyük toplam"
                For c = 1 To mPN
                    If OzIsNumCol(c) And mPKind(c) = K_NUM Then
                        If Not OzRate(c) Then OzAddC a, n, c
                    End If
                Next c
                OzSortCols a, n, 1
            End If
        Case "plan"
            If k = 1 Then
                why = "ana ölçüyle birlikte gidiyor, daha yuvarlak sayılar"
                OzAddC a, n, tA(5)
            ElseIf k = 2 And mainC > 0 And ms <> 0 Then
                why = "toplamı ana ölçüye yakın"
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
                why = "otomatik okumada miktar"
                OzAddC a, n, tA(6)
            ElseIf (tp = "int" And k = 1) Or (tp = "qty" And k = 2) Then
                why = "tam sayı, toplanabilir"
                For c = 1 To mPN
                    If OzIsNumCol(c) Then
                        If Not OzRate(c) And oSt(c, 6) >= 0.95 Then OzAddC a, n, c
                    End If
                Next c
                OzSortCols a, n, 1
            End If
        Case "small"
            If k = 1 Then
                why = "ana ölçüyle birlikte artan küçük sayım"
                OzAddC a, n, tA(12)
            ElseIf k = 2 And mainC > 0 And ms <> 0 Then
                why = "tam sayı, ana ölçüden çok küçük"
                For c = 1 To mPN
                    If c <> mainC And OzIsNumCol(c) Then
                        If Not OzRate(c) And oSt(c, 6) >= 0.95 And oSt(c, 2) > 0 And oSt(c, 2) < ms * 0.3 Then OzAddC a, n, c
                    End If
                Next c
                OzSortCols a, n, 1
            End If
        Case "avg", "rate", "any"
            If (tp = "avg" And k = 1) Or (tp = "rate" And k = 2) Then
                why = "kesirli, dar dağılımlı ölçüm (ortalaması alınır)"
                For c = 1 To mPN
                    If OzIsNumCol(c) Then
                        If OzMeanLike(c) Then OzAddC a, n, c
                    End If
                Next c
            ElseIf tp = "rate" And k = 1 Then
                why = "oran ya da puan gibi"
                For c = 1 To mPN
                    If OzIsNumCol(c) Then
                        If OzRate(c) Then OzAddC a, n, c
                    End If
                Next c
            ElseIf (tp = "avg" And k = 2) Or (tp = "any" And k = 1) Then
                why = "sayı sütunu"
                For c = 1 To mPN
                    If OzIsNumCol(c) Then OzAddC a, n, c
                Next c
            End If
        Case "price"
            If k = 1 Then
                why = "kesirli birim değer (değer = miktar × birim)"
                OzAddC a, n, tA(7)
            End If
        Case "value"
            If k = 1 Then
                why = "miktar × birim ile aynı"
                OzAddC a, n, tA(8)
            End If
        Case "thr"
            If k = 1 Then
                why = "miktar bazı satırlarda bunun altında"
                OzAddC a, n, tA(9)
            End If
        Case "item"
            If k = 1 Then
                why = "neredeyse her satırda farklı"
                OzAddC a, n, tA(10)
            End If
        Case "status"
            If k = 1 Then
                why = "az sayıda farklı değer"
                For c = 1 To mPN
                    If OzIsDim(c) And mPKind(c) <> K_ID And mPUniq(c) >= 2 And mPUniq(c) <= 8 Then OzAddC a, n, c
                Next c
            End If
        Case "dim"
            If k = 1 Then
                why = "ana ölçüyü en iyi açıklıyor"
                For c = 1 To tND
                    OzAddC a, n, tDims(c)
                Next c
            ElseIf k = 2 Then
                why = "kategori sütunu"
                For c = 1 To mPN
                    If OzIsDim(c) And mPKind(c) <> K_ID And mPUniq(c) >= 2 And mPUniq(c) <= 200 Then OzAddC a, n, c
                Next c
            End If
    End Select
    OzTier = n
End Function

' Otomatik okumanın rolleri: tA(1) tarih, 2 ileri tarih, 3 kayıt tarihi, 4 ana ölçü, 5 plan, 6 miktar, 7 birim, 8 değer, 9 eşik, 10 kalem, 11 veri türü (1 stok, 2 zaman, 3 liste), 12 alt oran payı, 13 dönemli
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

' Otomatik eşleştirme: mp(s) sütun, wy(s) neden; dönüş: uyum (0..1)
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
            ' kullanılmışları çıkar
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
                    ' kırılımda sıra açıklama payından; yalnız çok yakın olanlar eşit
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
                    why = why & " · eşitliği başlık bozdu"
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

' Eşleştirmeyi rollere uygula (otomatik okumanın üstüne)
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
        ' Ek ölçüler (yüzde oranın payı ayrıca gösterilmez)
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
    ' Kırılımlar: şablonun yuvaları önce, sonra otomatik sıradan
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
        If mp(s) > 0 Then oTplInfo = oTplInfo & " · " & IIf(OtoEN(), LCase$(OzSlotL(t, s)), LowerTrText(OzSlotL(t, s))) & ": " & mPNames(mp(s))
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

' Kayıt anahtarı kısa olsun: imzanın sayısal özeti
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

' Yuva türüne uyan sütunlar (açılır liste)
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
    ' Kayıtlı eşleştirme
    If OzTplLoad(t, mp) Then
        Select Case AskThree("Bu sütun yapısı için kayıtlı şablon var: " & OzTplNm(t) & vbCrLf & vbCrLf & "Evet: onunla kur" & vbCrLf & "Hayır: yeniden seç")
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
    s = "Hangi şablonla kurayım? (uyum yalnız değerlerden hesaplandı)" & vbCrLf
    For i = 1 To n
        t = ord(i)
        If fit(t) >= 0 Then
            s = s & i & " = " & OzTplNm(t) & T2(" (uyum %" & Format$(fit(t) * 100, "0") & ")", " (fit " & Format$(fit(t) * 100, "0") & "%)") & vbCrLf
        Else
            OzTplAuto t, mp, wy
            s = s & i & " = " & OzTplNm(t) & T2(" (kurulamaz: " & OzTplMissing(t, mp) & " yok)", " (cannot build: " & OzTplMissing(t, mp) & " missing)") & vbCrLf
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

' Eşleştirme sayfası: her yuva için açılır liste; düğmeye yeniden basınca uygulanır
Private Sub OzTplSheet(ByVal t As Long, ByRef mp() As Long, ByRef wy() As String)
    Dim sh As Object, s As Long, c As Long, r As Long, lc As Long, n As Long, tp As String
    Application.ScreenUpdating = False
    Set sh = NewReport(T2("Eşleştirme", "Mapping"))
    sh.Cells.Font.Size = 10
    sh.Columns("A").ColumnWidth = 2
    sh.Columns("B").ColumnWidth = 28
    sh.Columns("C").ColumnWidth = 26
    sh.Columns("D").ColumnWidth = 60
    sh.Range("B1").Value = "'Sütunları eşleştir: " & OzTplNm(t)
    sh.Range("B1").Font.Size = 16
    sh.Range("B1").Font.Bold = True
    sh.Range("B2").Value = "'Programın önerisi sarı hücrelerde. Yanlış olanı listeden değiştir, sonra şeritte Otopano > Özet > Şablondan kur düğmesine yeniden bas. * zorunlu."
    sh.Range("B2").Font.Color = RGB(110, 108, 104)
    sh.Range("B4").Value = "'Yuva"
    sh.Range("C4").Value = "'Sütun"
    sh.Range("D4").Value = "'Neden"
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
        ' Uygun sütunlar listesi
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
        Say "Kaynak sayfa bulunamadı: " & CStr(sh.Range("Z3").Value)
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
        Say "Eşleştirme kurulamadı." & IIf(Len(miss) > 0, vbCrLf & "Eksik: " & miss, "") & IIf(Len(bad) > 0, vbCrLf & "Türü uymayan: " & bad, "")
        Exit Sub
    End If
    OzTplSave t, mp
    OzTplApply t, mp
    OzBuildSheet
End Sub

