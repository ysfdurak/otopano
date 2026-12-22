' ---------- Raporu parçalarına ayırma ve kendi toplamlarını denetleme ----------
' Kurallar tarayıcıdaki html/src/denetim.js ile aynıdır; birini değiştirince ötekini de değiştir.

' Metindeki ya da sayı biçimindeki para birimi: TL, USD, EUR, GBP; yoksa boş
Private Function DnCur(ByVal s As String) As String
    Dim p As Long, w As String
    p = InStr(s, "[$")
    If p > 0 Then
        s = Mid$(s, p + 2)
        If Left$(s, 1) = "-" Then Exit Function
    End If
    w = DzWords(s)
    If InStr(s, ChrW$(8378)) > 0 Or InStr(w, " tl ") > 0 Or InStr(w, " try ") > 0 Or InStr(w, " turk lirasi ") > 0 Then
        DnCur = "TL"
    ElseIf InStr(s, ChrW$(8364)) > 0 Or InStr(w, " eur ") > 0 Or w = " euro " Or w = " avro " Then
        DnCur = "EUR"
    ElseIf InStr(s, ChrW$(163)) > 0 Or InStr(w, " gbp ") > 0 Or w = " sterlin " Then
        DnCur = "GBP"
    ElseIf InStr(s, "$") > 0 Or InStr(w, " usd ") > 0 Or w = " dolar " Or w = " dollar " Then
        DnCur = "USD"
    End If
End Function

' Değerin kendisi para birimi mi (tutar değil)
Private Function DnCode(ByVal v As Variant) As String
    Dim i As Long, s As String
    If VarType(v) <> vbString Then Exit Function
    s = Trim$(CStr(v))
    If Len(s) = 0 Or Len(s) > 12 Then Exit Function
    For i = 1 To Len(s)
        If Mid$(s, i, 1) >= "0" And Mid$(s, i, 1) <= "9" Then Exit Function
    Next i
    If UBound(Split(Trim$(DzWords(s)), " ")) > 1 Then Exit Function
    DnCode = DnCur(s)
End Function

Private Function DnFill(ByRef a As Variant, ByVal r As Long, ByVal nC As Long) As Long
    Dim c As Long
    For c = 1 To nC
        If Not DzBlank(a(r, c)) Then DnFill = DnFill + 1
    Next c
End Function

Private Function DnTotalWord(ByVal f As String) As Boolean
    DnTotalWord = (f = "toplam" Or f = "genel toplam" Or f = "ara toplam" Or f = "total" Or f = "grand total" Or f = "subtotal" Or f = "sub total" Or f = "sum")
End Function

' Yeni bir tablonun başlığı mı: hepsi ayrı metin, altında sayı ya da tarih taşıyan bir satır var
Private Function DnHeadAt(ByRef a As Variant, ByVal r As Long, ByVal nR As Long, ByVal nC As Long) As Boolean
    Dim c As Long, n As Long, seen As Object, f As String, hit As Boolean, m As Long
    If r >= nR Then Exit Function
    For c = 1 To nC
        If Not DzBlank(a(r, c)) Then
            If Not DzTextCell(a(r, c)) Then Exit Function
            n = n + 1
        End If
    Next c
    If n < 2 Then Exit Function
    Set seen = NewSet()
    For c = 1 To nC
        If Not DzBlank(a(r, c)) Then
            f = Fold(CStr(a(r, c)))
            If DnTotalWord(f) Then Exit Function
            If IndexGet(seen, f) > 0 Then Exit Function
            IndexPut seen, f, 1
        End If
        If Not DzBlank(a(r + 1, c)) Then
            m = m + 1
            If DzBlank(a(r, c)) Then Exit Function
            If Not DzTextCell(a(r + 1, c)) Then hit = True
        End If
    Next c
    DnHeadAt = (hit And m >= 2)
End Function

Private Function DnKey(ByRef a As Variant, ByVal r As Long, ByVal nC As Long) As String
    Dim c As Long
    For c = 1 To nC
        DnKey = DnKey & "|" & Fold(DzTxt(a(r, c)))
    Next c
End Function

' Önceki tabloda sayı duran (ya da hiç dolu olmayan) bir sütunda şimdi başlık metni varsa bu ayrı bir tablodur
Private Function DnNewKind(ByRef a As Variant, ByVal h As Long, ByVal r As Long, ByVal nC As Long) As Boolean
    Dim c As Long, k As Long, n As Long, m As Long
    For c = 1 To nC
        If Not DzBlank(a(r, c)) Then
            n = 0
            m = 0
            For k = h + 1 To r - 1
                If n < 50 And Not DzBlank(a(k, c)) Then
                    n = n + 1
                    If Not DzTextCell(a(k, c)) Then m = m + 1
                End If
            Next k
            If n = 0 Then
                DnNewKind = True
            ElseIf m / n >= 0.5 Then
                DnNewKind = True
            End If
            If DnNewKind Then Exit Function
        End If
    Next c
End Function

' Bir sayfada birden çok tablo. Seçili hücrenin bulunduğu tablo kalır; başlığı aynı olan parçalar tek tabloda toplanır,
' üstlerindeki ad "Bölüm" sütunu olur. rn: satırların, cn: sütunların sayfadaki numarası. Değiştiyse True
Private Function DnSplit(ByRef a As Variant, ByRef nR As Long, ByRef nC As Long, ByRef rn() As Long, ByRef cn() As Long, ByVal aR As Long, ByVal aC As Long, ByRef why As String) As Boolean
    Dim c As Long, r As Long, i As Long, k As Long, n As Long, s1() As Long, s2() As Long, nS As Long, u As Long, ok As Boolean, hr As Long, len1 As Long, mn As Long, mx As Long, pick As Long, b() As Variant, seen As Object, twin As Boolean, f As String
    Dim atR() As Long, hRw() As Long, nP As Long, head As Long, dat As Long, gap As Boolean, cand As Long, grp() As Long, nG As Long, keys() As String, cnt() As Long, ttl() As String, named As Boolean, e As Long, o As Long, sz() As Long
    ReDim rn(1 To nR)
    ReDim cn(1 To nC)
    For r = 1 To nR
        rn(r) = r
    Next r
    For c = 1 To nC
        cn(c) = c
    Next c
    If nR < 5 Or nR > 60000 Then Exit Function
    ' Yan yana iki tablo: arada boş sütun var; adlar tekrar ediyor ya da biri belirgin daha kısa
    If nC >= 5 And nR <= 20000 Then
        ReDim s1(1 To nC)
        ReDim s2(1 To nC)
        k = 0
        For c = 1 To nC + 1
            u = 0
            If c <= nC Then
                For r = 1 To nR
                    If Not DzBlank(a(r, c)) Then
                        u = 1
                        Exit For
                    End If
                Next r
            End If
            If u = 1 And k = 0 Then
                k = c
            ElseIf u = 0 And k > 0 Then
                nS = nS + 1
                s1(nS) = k
                s2(nS) = c - 1
                k = 0
            End If
        Next c
        If nS >= 2 And nS <= 6 Then
            ok = True
            For i = 1 To nS
                If s2(i) = s1(i) Then ok = False
            Next i
            hr = 0
            mn = nR
            Set seen = NewSet()
            For i = 1 To nS
                If ok Then
                    ReDim b(1 To nR, 1 To s2(i) - s1(i) + 1)
                    len1 = 0
                    For r = 1 To nR
                        For c = s1(i) To s2(i)
                            b(r, c - s1(i) + 1) = a(r, c)
                        Next c
                        If DnFill(b, r, UBound(b, 2)) > 0 Then len1 = len1 + 1
                    Next r
                    k = 0
                    For r = 1 To IIf(nR < 30, nR, 30)
                        If k = 0 Then
                            If DnHeadAt(b, r, nR, UBound(b, 2)) Then k = r
                        End If
                    Next r
                    If k = 0 Or (hr > 0 And k <> hr) Then ok = False
                    hr = k
                    If ok Then
                        For c = 1 To UBound(b, 2)
                            f = Fold(DzTxt(b(k, c)))
                            If Len(f) > 0 Then
                                If IndexGet(seen, f) > 0 And IndexGet(seen, f) <> i Then twin = True
                                IndexPut seen, f, i
                            End If
                        Next c
                    End If
                    If len1 < mn Then mn = len1
                    If len1 > mx Then mx = len1
                End If
            Next i
            If ok And (twin Or mx - mn >= 2) Then
                pick = 1
                For i = 1 To nS
                    If aC >= s1(i) And aC <= s2(i) Then pick = i
                Next i
                n = s2(pick) - s1(pick) + 1
                ReDim b(1 To nR, 1 To n)
                ReDim cn(1 To n)
                For c = 1 To n
                    cn(c) = s1(pick) + c - 1
                    For r = 1 To nR
                        b(r, c) = a(r, cn(c))
                    Next r
                Next c
                a = b
                nC = n
                DnSplit = True
                why = T2("yan yana " & nS & " tablodan seçili hücrenin bulunduğu alınacak (öteki için o tablodan bir hücre seçip yeniden bas)", "of the " & nS & " tables side by side, the one with the selected cell will be used (select a cell in the other one and run again for it)")
            End If
        End If
    End If
    ' Alt alta tablolar
    ReDim atR(1 To 1)
    ReDim hRw(1 To 1)
    gap = True
    cand = 1
    For r = 1 To nR
        n = DnFill(a, r, nC)
        If n = 0 Then
            gap = True
            cand = r + 1
        ElseIf n = 1 Then
            If Not gap Then cand = r
            gap = True
        Else
            ok = False
            If r < nR Then
                If DzTextCell(a(r, 1)) Or DzBlank(a(r, 1)) Then
                    If DnHeadAt(a, r, nR, nC) Then
                        If head = 0 Then
                            ok = True
                        ElseIf dat >= 1 Then
                            If DnKey(a, r, nC) = DnKey(a, head, nC) Then
                                ok = True
                            ElseIf gap Then
                                ok = DnNewKind(a, head, r, nC)
                            End If
                        End If
                    End If
                End If
            End If
            If ok Then
                nP = nP + 1
                ReDim Preserve atR(1 To nP)
                ReDim Preserve hRw(1 To nP)
                If head = 0 Then
                    atR(nP) = 1
                Else
                    atR(nP) = cand
                    If cand <= hRw(nP - 1) Or cand > r Then atR(nP) = r
                End If
                hRw(nP) = r
                head = r
                dat = 0
            ElseIf head > 0 Then
                dat = dat + 1
            End If
            gap = False
        End If
    Next r
    If nP < 2 Then Exit Function
    ReDim grp(1 To nP)
    ReDim keys(1 To nP)
    ReDim cnt(1 To nP)
    ReDim sz(1 To nP)
    ReDim ttl(1 To nP)
    For i = 1 To nP
        f = DnKey(a, hRw(i), nC)
        For k = 1 To nG
            If keys(k) = f Then grp(i) = k
        Next k
        If grp(i) = 0 Then
            nG = nG + 1
            keys(nG) = f
            grp(i) = nG
        End If
        If i < nP Then e = atR(i + 1) - 1 Else e = nR
        cnt(grp(i)) = cnt(grp(i)) + 1
        sz(grp(i)) = sz(grp(i)) + e - hRw(i)
        For r = hRw(i) - 1 To atR(i) Step -1
            n = DnFill(a, r, nC)
            If n = 1 Then
                For c = 1 To nC
                    If Not DzBlank(a(r, c)) Then ttl(i) = DzTxt(a(r, c))
                Next c
                Exit For
            ElseIf n > 1 Then
                Exit For
            End If
        Next r
    Next i
    ' Seçili hücrenin tablosu; hücre tabloların dışındaysa en büyüğü
    pick = 1
    For k = 2 To nG
        If sz(k) > sz(pick) Then pick = k
    Next k
    For i = 1 To nP
        If i < nP Then e = atR(i + 1) - 1 Else e = nR
        If aR >= hRw(i) And aR <= e Then pick = grp(i)
    Next i
    named = (cnt(pick) > 1)
    Set seen = NewSet()
    For i = 1 To nP
        If grp(i) = pick And named Then
            If Len(ttl(i)) = 0 Then
                named = False
            ElseIf IndexGet(seen, Fold(ttl(i))) > 0 Then
                named = False
            Else
                IndexPut seen, Fold(ttl(i)), 1
            End If
        End If
    Next i
    n = 0
    For i = 1 To nP
        If grp(i) = pick Then
            If i < nP Then e = atR(i + 1) - 1 Else e = nR
            n = n + e - hRw(i) + IIf(n = 0, hRw(i) - atR(i) + 1, 0)
        End If
    Next i
    u = IIf(named, 1, 0)
    ReDim b(1 To n, 1 To nC + u)
    ReDim rn(1 To n)
    o = 0
    For i = 1 To nP
        If grp(i) = pick Then
            If i < nP Then e = atR(i + 1) - 1 Else e = nR
            For r = IIf(o = 0, atR(i), hRw(i) + 1) To e
                o = o + 1
                rn(o) = r
                For c = 1 To nC
                    b(o, c + u) = a(r, c)
                Next c
                If named And r >= hRw(i) Then
                    If DnFill(a, r, nC) > 0 Then b(o, 1) = IIf(r = hRw(i), T2("Bölüm", "Section"), ttl(i))
                End If
            Next r
        End If
    Next i
    a = b
    nR = n
    If named Then
        ReDim s1(1 To nC + 1)
        For c = 1 To nC
            s1(c + 1) = cn(c)
        Next c
        nC = nC + 1
        ReDim cn(1 To nC)
        For c = 1 To nC
            cn(c) = s1(c)
        Next c
    End If
    If cnt(pick) > 1 Then why = why & IIf(Len(why) > 0, "; ", "") & T2("aynı başlıkla tekrar eden " & cnt(pick) & " parça tek tabloda toplanacak", cnt(pick) & " parts repeating the same heading will be joined into one table")
    If nG > 1 Then why = why & IIf(Len(why) > 0, "; ", "") & T2("sayfada " & nG & " ayrı tablo var, seçili hücrenin bulunduğu alınacak (öteki için o tablodan bir hücre seçip yeniden bas)", "the sheet holds " & nG & " separate tables; the one with the selected cell will be used (select a cell in the other one and run again for it)")
    DnSplit = True
End Function

' Tutarların para birimi hücrede ya da sayı biçiminde duruyorsa satır başına kodu. Tek para birimi varsa False
Private Function DnCurrency(ByVal ur As Object, ByRef b As Variant, ByVal nR As Long, ByVal nC As Long, ByRef rb() As Long, ByRef cn() As Long, ByRef cv() As String) As Boolean
    Dim c As Long, r As Long, n As Long, m As Long, f As Variant, s As String, first As String, two As Boolean, isT As Boolean, mixF As Boolean, isN As Boolean
    ReDim cv(1 To nR)
    For c = 1 To nC
        n = 0
        m = 0
        For r = 1 To IIf(nR < 300, nR, 300)
            If Not DzBlank(b(r, c)) Then
                n = n + 1
                If Len(DnCode(b(r, c))) > 0 Then m = m + 1
            End If
        Next r
        If n > 0 Then
            If m / n >= 0.9 Then Exit Function
        End If
    Next c
    For c = 1 To nC
        If cn(c) > 0 Then
            isT = False
            isN = False
            For r = 1 To IIf(nR < 300, nR, 300)
                If VarType(b(r, c)) = vbString Then
                    If b(r, c) Like "*#*" And Len(DnCur(CStr(b(r, c)))) > 0 Then isT = True
                ElseIf DzNum(b(r, c)) Then
                    isN = True
                End If
            Next r
            mixF = False
            If isN And nR <= 20000 Then
                f = ur.Columns(cn(c)).NumberFormat
                If IsNull(f) Then mixF = True
            End If
            If isT Or mixF Then
                For r = 1 To nR
                    s = ""
                    If VarType(b(r, c)) = vbString Then
                        If b(r, c) Like "*#*" And Len(b(r, c)) <= 40 Then
                            s = DnCur(CStr(b(r, c)))
                            If Len(s) > 0 And IsEmpty(ParseNum(CleanSpaces(CStr(b(r, c))), ",")) Then s = ""
                        End If
                    ElseIf mixF And DzNum(b(r, c)) Then
                        s = DnCur(CStr(ur.Cells(rb(r), cn(c)).NumberFormat))
                    End If
                    If Len(s) > 0 Then
                        If Len(cv(r)) > 0 And cv(r) <> s Then Exit Function
                        cv(r) = s
                        If Len(first) = 0 Then
                            first = s
                        ElseIf s <> first Then
                            two = True
                        End If
                    End If
                Next r
            End If
        End If
    Next c
    DnCurrency = two
End Function

' Para birimi sütunu ve en çok satırı olan para birimi
Private Sub DnFindCur()
    Dim c As Long, i As Long, v As Variant, s As String, k(1 To 6) As String, m(1 To 6) As Long, n As Long, j As Long, ok As Boolean, hasM As Boolean
    oCur = 0
    oCurV = ""
    For c = 1 To mPN
        If mPKind(c) = K_NUM Then
            If Not OzNonAdd(c) Then hasM = True
        End If
    Next c
    If Not hasM Then Exit Sub
    For c = 1 To mPN
        If oCur = 0 And mPKind(c) = K_CAT And mPUniq(c) >= 2 And mPUniq(c) <= 6 Then
            v = OzCol(c)
            n = 0
            ok = True
            For i = 1 To UBound(v)
                If ok And Not DzBlank(v(i)) Then
                    If Len(DnCode(v(i))) = 0 Then
                        ok = False
                    Else
                        s = CStr(v(i))
                        For j = 1 To n
                            If k(j) = s Then Exit For
                        Next j
                        If j > n Then
                            If n = 6 Then
                                ok = False
                                j = 6
                            Else
                                n = n + 1
                                k(n) = s
                                m(n) = 0
                            End If
                        End If
                        m(j) = m(j) + 1
                    End If
                End If
            Next i
            If ok And n >= 2 Then
                oCur = c
                j = 1
                For i = 2 To n
                    If m(i) > m(j) Then j = i
                Next i
                oCurV = k(j)
            End If
        End If
    Next c
End Sub

' Aynı ölçekte (en çok 10) puanlanan soru sütunları: Soru + Puan satırları
Private Function DnSurvey(ByRef b As Variant, ByVal nR As Long, ByVal nC As Long, ByRef hd() As Variant, ByRef outA As Variant, ByRef oC As Long, ByRef why As String) As Long
    Dim c As Long, r As Long, i As Long, n As Long, ok As Boolean, u As Long, sn(0 To 10) As Boolean, mx As Double, use() As Boolean, nU As Long, s As String, st As String, w As Variant, stem As Long, p As Long, asks() As Boolean, isSt() As Boolean, top As Double, k As Long, seen As Object
    If nR < 5 Then Exit Function
    ReDim use(1 To nC)
    ReDim asks(1 To nC)
    ReDim isSt(1 To nC)
    For c = 1 To nC
        s = DzWords(CStr(hd(c)))
        ok = Len(hd(c)) > 0
        For Each w In Array("id", "no", "kod", "kodu", "code", "numara", "sicil", "adet", "miktar", "sayi", "sayisi", "yil", "ay", "hafta", "gun", "donem", "year", "month", "week", "day")
            If InStr(s, " " & w & " ") > 0 Then ok = False
        Next w
        n = 0
        u = 0
        mx = 0
        For i = 0 To 10
            sn(i) = False
        Next i
        If ok Then
            For r = 1 To nR
                If Not DzBlank(b(r, c)) Then
                    n = n + 1
                    If Not DzNum(b(r, c)) Then
                        ok = False
                    ElseIf b(r, c) < 0 Or b(r, c) > 10 Or b(r, c) <> Int(b(r, c)) Then
                        ok = False
                    Else
                        If Not sn(b(r, c)) Then u = u + 1
                        sn(b(r, c)) = True
                        If b(r, c) > mx Then mx = b(r, c)
                    End If
                    If Not ok Then Exit For
                End If
            Next r
        End If
        If ok And n >= nR * 0.5 And u >= 3 Then
            st = Trim$(s)
            p = Len(st)
            Do While p > 0
                If Mid$(st, p, 1) < "0" Or Mid$(st, p, 1) > "9" Then Exit Do
                p = p - 1
            Loop
            If p < Len(st) Then
                st = Trim$(Left$(st, p))
                isSt(c) = (st = "" Or st = "soru" Or st = "s" Or st = "q" Or st = "question" Or st = "madde" Or st = "item" Or st = "ifade")
            End If
            asks(c) = (Right$(Trim$(CStr(hd(c))), 1) = "?" Or UBound(Split(CleanSpaces(CStr(hd(c))), " ")) >= 2)
            If isSt(c) Then stem = stem + 1
            If isSt(c) Or asks(c) Then
                use(c) = True
                If mx > top Then top = mx
            End If
        End If
    Next c
    For c = 1 To nC
        If use(c) And Not asks(c) And stem < 2 Then use(c) = False
        If use(c) Then nU = nU + 1
    Next c
    If nU < 2 Or top < 3 Or CDbl(nR) * nU > 900000# Then Exit Function
    ' Katılımcı numarası her soruda tekrar edeceği için düz sayfaya alınmaz (toplanacak bir ölçü sanılmasın)
    For c = 1 To nC
        If Not use(c) And Len(hd(c)) > 0 Then
            Set seen = NewSet()
            ok = True
            For r = 1 To nR
                If Not DzNum(b(r, c)) Then
                    ok = False
                ElseIf IndexGet(seen, CStr(b(r, c))) > 0 Then
                    ok = False
                Else
                    IndexPut seen, CStr(b(r, c)), 1
                End If
                If Not ok Then Exit For
            Next r
            If ok Then hd(c) = ""
        End If
    Next c
    oC = 2
    For c = 1 To nC
        If Not use(c) And Len(hd(c)) > 0 Then oC = oC + 1
    Next c
    ReDim outA(1 To nR * nU + 1, 1 To oC)
    k = 0
    For c = 1 To nC
        If Not use(c) And Len(hd(c)) > 0 Then
            k = k + 1
            outA(1, k) = hd(c)
        End If
    Next c
    outA(1, oC - 1) = T2("Soru", "Question")
    outA(1, oC) = T2("Puan", "Score")
    n = 1
    For r = 1 To nR
        For c = 1 To nC
            If use(c) Then
                If Not DzBlank(b(r, c)) Then
                    n = n + 1
                    k = 0
                    For i = 1 To nC
                        If Not use(i) And Len(hd(i)) > 0 Then
                            k = k + 1
                            outA(n, k) = b(r, i)
                        End If
                    Next i
                    outA(n, oC - 1) = hd(c)
                    outA(n, oC) = b(r, c)
                End If
            End If
        Next c
    Next r
    why = T2("yan yana duran " & nU & " soru satırlara çevrilecek (puanlar toplanmaz, ortalaması alınır)", nU & " side-by-side questions will become rows (scores are averaged, not added)")
    DnSurvey = n
End Function

' ---------- Raporun kendi toplamlarını denetleme ----------
Private Sub DnReset()
    mDnOk = 0
    mDnBad = 0
    mDnText = ""
    mDnRow = 0
    mDnCol = 0
End Sub

Private Function DnF(ByVal x As Double) As String
    If Abs(x - Fix(x)) < 0.005 Then DnF = Format$(x, "#,##0") Else DnF = Format$(x, "#,##0.00")
End Function

Private Function DnEq(ByVal a As Double, ByVal b As Double) As Boolean
    Dim t As Double
    t = Abs(b) * 0.000001
    If t < 0.05 Then t = 0.05
    DnEq = (Abs(a - b) <= t)
End Function

' Hücredeki sayı; metin olarak yazılmışsa isT
Private Function DnNum(ByVal v As Variant, ByRef x As Double, ByRef isT As Boolean) As Boolean
    Dim p As Variant, s As String
    isT = False
    If DzNum(v) Then
        x = CDbl(v)
        DnNum = True
    ElseIf VarType(v) = vbString Then
        s = CleanSpaces(CStr(v))
        If Len(s) > 0 And Len(s) <= 30 Then
            p = ParseNum(s, ",")
            If Not IsEmpty(p) Then
                x = CDbl(p)
                isT = True
                DnNum = True
            End If
        End If
    End If
End Function

Private Sub DnAddBad(ByVal lbl As String, ByVal rw As Long, ByVal cl As Long, ByVal nm As String, ByVal said As Double, ByVal calc As Double, ByVal why As String)
    Dim d As Double
    mDnBad = mDnBad + 1
    If mDnRow = 0 Then
        mDnRow = rw
        mDnCol = cl
    End If
    If mDnBad > 6 Then Exit Sub
    d = said - calc
    mDnText = mDnText & "- " & lbl & ", " & T2(rw & ". satır, ", "row " & rw & ", ") & nm & ": " & T2("raporda " & DnF(said) & " yazıyor, satırların toplamı " & DnF(calc) & " (" & DnF(Abs(d)) & IIf(d > 0, " fazla", " eksik") & "). ", "the report says " & DnF(said) & ", the rows add up to " & DnF(calc) & " (" & DnF(Abs(d)) & IIf(d > 0, " too high", " too low") & "). ") & why & vbCrLf
End Sub

' Farkın nedeni. k: 1 tek metin sayı, 2 birden çok metin sayı, 3 toplama girmemiş satır, 4 iki kez toplanmış satır
Private Function DnWhy(ByVal k As Long, ByVal rw As Long, ByVal n As Long) As String
    Dim s As String
    Select Case k
        Case 1
            s = T2("# numaralı satırdaki sayı metin olarak yazılmış; Excel toplamına girmemiş.", "The number in row # is stored as text, so Excel left it out.")
        Case 2
            s = T2("@ sayı (ilki # numaralı satırda) metin olarak yazılmış; Excel toplamına girmemiş.", "@ numbers (first in row #) are stored as text, so Excel left them out.")
        Case 3
            s = T2("Fark, # numaralı satırdaki değere eşit; toplam formülü o satırı almıyor olabilir.", "The gap equals the value in row #; the total formula may be missing that row.")
        Case 4
            s = T2("Fark, # numaralı satırdaki değere eşit; o satır iki kez toplanmış olabilir.", "The gap equals the value in row #; that row may have been added twice.")
    End Select
    DnWhy = Replace(Replace(s, "#", CStr(rw)), "@", CStr(n))
End Function

' Adı tutar, ciro, satış, adet olan sütun toplanır (birim fiyat değilse)
Private Function DnSumName(ByVal c As Long) As Boolean
    Dim s As String, w As Variant
    s = DzWords(mPNames(c))
    For Each w In Array("fiyat", "price", "birim", "unit")
        If InStr(s, " " & w) > 0 Then Exit Function
    Next w
    For Each w In Array("ciro", "gelir", "revenue", "satis", "sales", "tutar", "amount", "kar ", "profit", "toplam", "total", "adet", "miktar", "quantity", "qty")
        If InStr(s, " " & w) > 0 Then DnSumName = True
    Next w
End Function

' b: gövde, rw: gövde satırlarının sayfadaki satır numarası, cw: sütunların sayfadaki numarası
Private Sub DnAudit(ByRef b As Variant, ByVal nR As Long, ByVal nC As Long, ByRef hd() As Variant, ByRef rw() As Long, ByRef cw() As Long, ByVal pre As String)
    Dim kn As Object, kd() As Long, sb() As String, lb() As String, r As Long, c As Long, k As Long, f As String, g As String, numC() As Boolean, n As Long, m As Long, t As Long, x As Double, y As Double, isT As Boolean, w As Variant, s As String
    Dim lastT As Long, hasT As Boolean, s1 As Double, s2 As Double, n1 As Long, n2 As Long, mx As Double, cs As Double, cn As Long, useSub As Boolean, col As Long, got As Long, bd As Long, bc() As Long, bs() As Double, bx() As Double, bw() As String, i As Long, d As Double, hit As Long, hits As Long, tx As Double, tn As Long, t1 As Long, why As String, lo As Long, inS As Boolean
    If nR < 3 Or nR > 60000 Then Exit Sub
    ReDim kd(1 To nR)
    ReDim sb(1 To nR)
    ReDim lb(1 To nR)
    Set kn = NewSet()
    DzKnown b, nR, nC, kn
    For r = 1 To nR
        k = 0
        For c = 1 To nC
            If kd(r) = 0 And k < 3 And VarType(b(r, c)) = vbString Then
                f = Fold(CStr(b(r, c)))
                If Len(f) > 0 Then
                    k = k + 1
                    If f = "genel toplam" Or f = "grand total" Then
                        kd(r) = 2
                    ElseIf DnTotalWord(f) Then
                        kd(r) = 1
                    Else
                        g = f
                        If Right$(f, 7) = " toplam" Then g = Left$(f, Len(f) - 7)
                        If Right$(f, 8) = " toplami" Then g = Left$(f, Len(f) - 8)
                        If Right$(f, 6) = " total" Then g = Left$(f, Len(f) - 6)
                        If g <> f Then
                            If IndexGet(kn, g) > 0 Then
                                kd(r) = 3
                                sb(r) = g
                            End If
                        End If
                    End If
                    If kd(r) > 0 Then
                        lb(r) = CleanSpaces(CStr(b(r, c)))
                        hasT = True
                    End If
                End If
            End If
        Next c
    Next r
    If Not hasT Then Exit Sub
    ReDim numC(1 To nC)
    For c = 1 To nC
        s = DzWords(CStr(hd(c)))
        numC(c) = (Len(hd(c)) > 0)
        For Each w In Array("id", "no", "kod", "kodu", "code", "numara", "numarasi", "sku", "barkod", "barcode", "yas", "age", "nps")
            If InStr(s, " " & w & " ") > 0 Then numC(c) = False
        Next w
        For Each w In Array("oran", "rate", "ratio", "yuzde", "percent", "puan", "skor", "score", "marj", "margin", "ortalama", "avg", "average", "mean", "sicaklik", "temp", "derece", "kidem", "doluluk", "verim")
            If InStr(s, " " & w) > 0 Then numC(c) = False
        Next w
        If numC(c) Then
            n = 0
            m = 0
            t = 0
            For r = 1 To nR
                If kd(r) = 0 And Not DzBlank(b(r, c)) Then
                    n = n + 1
                    If DnNum(b(r, c), x, isT) Then
                        m = m + 1
                        If isT Then t = t + 1
                    End If
                End If
            Next r
            If n = 0 Then
                numC(c) = False
            ElseIf m / n < 0.85 Then
                numC(c) = False
            End If
        End If
    Next c
    ReDim bc(1 To nC)
    ReDim bs(1 To nC)
    ReDim bx(1 To nC)
    ReDim bw(1 To nC)
    For r = 1 To nR
        If kd(r) > 0 Then
            ' Alt toplamın adı hangi sütunda geçiyor
            col = 0
            If kd(r) = 3 Then
                For c = 1 To IIf(nC < 4, nC, 4)
                    If col = 0 Then
                        For i = 1 To r - 1
                            If kd(i) = 0 And VarType(b(i, c)) = vbString Then
                                If Fold(CStr(b(i, c))) = sb(r) Then
                                    col = c
                                    Exit For
                                End If
                            End If
                        Next i
                    End If
                Next c
            End If
            got = 0
            bd = 0
            For c = 1 To nC
                If numC(c) Then
                    If DnNum(b(r, c), y, isT) Then
                        s1 = 0
                        s2 = 0
                        n1 = 0
                        n2 = 0
                        mx = -1E+300
                        For i = 1 To r - 1
                            If kd(i) = 0 Then
                                If DnNum(b(i, c), x, isT) Then
                                    If kd(r) = 3 And col > 0 Then
                                        inS = False
                                        If VarType(b(i, col)) = vbString Then inS = (Fold(CStr(b(i, col))) = sb(r))
                                    Else
                                        inS = True
                                    End If
                                    If inS Then
                                        s1 = s1 + x
                                        n1 = n1 + 1
                                        If x > mx Then mx = x
                                    End If
                                    If i > lastT Then
                                        s2 = s2 + x
                                        n2 = n2 + 1
                                    End If
                                End If
                            End If
                        Next i
                        If n1 > 0 Then
                            If DnEq(y, s1) Or (kd(r) <> 2 And n2 > 0 And DnEq(y, s2)) Then
                                got = got + 1
                            Else
                                ' Genel toplam değilse son toplamdan beri olan satırlar daha yakınsa o alınır
                                lo = 0
                                cs = s1
                                cn = n1
                                If kd(r) = 1 And n2 > 0 And lastT > 0 Then
                                    If Abs(y - s2) < Abs(y - s1) Then
                                        cs = s2
                                        cn = n2
                                        lo = lastT
                                    End If
                                End If
                                If Not (DnEq(y, cs / cn) Or DnEq(y, mx) Or y = cn Or cs = 0) Then
                                    If Abs(y - cs) / Abs(cs) <= 0.5 Then
                                        ' Farkın nedeni
                                        d = cs - y
                                        hit = 0
                                        hits = 0
                                        tx = 0
                                        tn = 0
                                        why = ""
                                        For i = lo + 1 To r - 1
                                            If kd(i) = 0 Then
                                                inS = True
                                                If kd(r) = 3 And col > 0 Then
                                                    inS = False
                                                    If VarType(b(i, col)) = vbString Then inS = (Fold(CStr(b(i, col))) = sb(r))
                                                End If
                                                If inS Then
                                                    If DnNum(b(i, c), x, isT) Then
                                                        If isT Then
                                                            tx = tx + x
                                                            tn = tn + 1
                                                            If tn = 1 Then t1 = i
                                                        End If
                                                        If x <> 0 And DnEq(Abs(d), x) Then
                                                            hits = hits + 1
                                                            hit = i
                                                        End If
                                                    End If
                                                End If
                                            End If
                                        Next i
                                        If tn > 0 And DnEq(d, tx) Then
                                            If tn = 1 Then why = DnWhy(1, rw(t1), 1) Else why = DnWhy(2, rw(t1), tn)
                                        ElseIf hits = 1 And d > 0 Then
                                            why = DnWhy(3, rw(hit), 1)
                                        ElseIf hits = 1 Then
                                            why = DnWhy(4, rw(hit), 1)
                                        End If
                                        got = got + 1
                                        bd = bd + 1
                                        bc(bd) = c
                                        bs(bd) = y
                                        bx(bd) = cs
                                        bw(bd) = why
                                    End If
                                End If
                            End If
                        End If
                    End If
                End If
            Next c
            ' Hiçbiri tutmuyorsa toplamın neyi topladığı yanlış anlaşılmış olabilir: hüküm verilmez
            If Not (got >= 3 And bd = got) Then
                mDnOk = mDnOk + got - bd
                For i = 1 To bd
                    DnAddBad pre & lb(r), rw(r), cw(bc(i)), CStr(hd(bc(i))), bs(i), bx(i), bw(i)
                Next i
            End If
            If kd(r) <> 2 Then lastT = r
        End If
    Next r
End Sub

' Satır toplamı sütunu: yan yana dönemlerin toplamı
Private Sub DnAuditRows(ByRef b As Variant, ByVal nR As Long, ByVal nC As Long, ByRef hd() As Variant, ByRef kd() As Long, ByVal kn As Long, ByRef rs() As String, ByRef rw() As Long, ByRef cw() As Long)
    Dim c As Long, r As Long, k As Long, f As String, x As Double, y As Double, s As Double, isT As Boolean, n As Long, g As Long, bd As Long, st As String, br() As Long, bs() As Double, lbl As String, one As Boolean, tc As Long, tw() As String
    one = True
    For c = 1 To nC
        If kd(c) = kn Then
            If Len(st) = 0 Then
                st = "|" & Fold(rs(c))
            ElseIf st <> "|" & Fold(rs(c)) Then
                one = False
            End If
            n = n + 1
        End If
    Next c
    If Not one Or n < 2 Then Exit Sub
    ReDim br(1 To nR)
    ReDim bs(1 To nR)
    ReDim tw(1 To nR)
    For c = 1 To nC
        f = Fold(CStr(hd(c)))
        If kd(c) = 0 And (DnTotalWord(f) Or f = "yillik toplam" Or f = "yil toplami") Then
            g = 0
            bd = 0
            For r = 1 To nR
                If DzNum(b(r, c)) Then
                    y = CDbl(b(r, c))
                    s = 0
                    n = 0
                    tc = 0
                    For k = 1 To nC
                        If kd(k) = kn Then
                            If DnNum(b(r, k), x, isT) Then
                                s = s + x
                                n = n + 1
                                If isT Then tc = k
                            End If
                        End If
                    Next k
                    If n > 0 Then
                        g = g + 1
                        If Not DnEq(y, s) Then
                            bd = bd + 1
                            br(bd) = r
                            bs(bd) = s
                            tw(bd) = ""
                            If tc > 0 Then tw(bd) = T2(hd(tc) & " değeri metin olarak yazılmış.", hd(tc) & " is stored as text.")
                        End If
                    End If
                End If
            Next r
            If bd <= g / 2 Then
                mDnOk = mDnOk + g - bd
                For k = 1 To bd
                    lbl = ""
                    For n = 1 To IIf(nC < 3, nC, 3)
                        If Len(lbl) = 0 And VarType(b(br(k), n)) = vbString Then lbl = CleanSpaces(CStr(b(br(k), n)))
                    Next n
                    DnAddBad IIf(Len(lbl) > 0, lbl, T2("Satır", "Row")), rw(br(k)), cw(c), CStr(hd(c)), CDbl(b(br(k), c)), bs(k), tw(k)
                Next k
            End If
        End If
    Next c
End Sub

Private Function DnSummary() As String
    If mDnBad > 0 Then
        DnSummary = T2("Raporunda " & mDnBad & " toplam tutmuyor", mDnBad & " totals in your report do not add up") & IIf(mDnOk > 0, T2(" (" & mDnOk & " toplam tutuyor)", " (" & mDnOk & " match)"), "") & ":" & vbCrLf & vbCrLf & mDnText
        If mDnBad > 6 Then DnSummary = DnSummary & T2("... ve " & (mDnBad - 6) & " tane daha.", "... and " & (mDnBad - 6) & " more.") & vbCrLf
    ElseIf mDnOk > 0 Then
        DnSummary = T2("Raporda yazan " & mDnOk & " toplam satırlardan yeniden hesaplandı, hepsi tutuyor.", mDnOk & " totals in the report were recalculated from the rows; they all match.")
    End If
End Function

' Şerit: Toplamları denetle. Hiçbir şey değiştirmez; tutmayan ilk toplama gider
Public Sub X_ToplamDenetle()
    Dim ws As Object, s As String
    On Error GoTo Fail
    Set ws = ActiveSheet
    If TypeName(ws) <> "Worksheet" Then Exit Sub
    mDnOnly = True
    DnReset
    If OzDuz() Then s = ""
    mDnOnly = False
    s = DnSummary()
    If Len(s) = 0 Then s = T2("Bu sayfada Toplam, Genel Toplam ya da ara toplam satırı bulunamadı; denetlenecek bir şey yok.", "No Total, Grand Total or subtotal rows were found on this sheet, so there is nothing to check.")
    If mDnBad > 0 And mDnRow > 0 Then
        ws.Cells(mDnRow, mDnCol).Select
        s = s & vbCrLf & T2("Tutmayan ilk toplam seçildi. Sayfanda hiçbir şey değiştirilmedi.", "The first total that is off is selected. Nothing on your sheet was changed.")
    End If
    Say s
    Exit Sub
Fail:
    mDnOnly = False
    Oops
End Sub

' ---------- Her ay ya da şube ayrı sayfada ----------
' Etkin sayfayla başlığı aynı olan sayfalar tek "Birleşik (düz)" sayfasında toplanır. Dönen değer: devam edilsin mi
Private Function DnSheets() As Boolean
    Dim wb As Object, ws As Object, w0 As Object, key As String, k As String, nS As Long, sh() As Object, hr() As Long, h As Long, a As Variant, nR As Long, nC As Long, c As Long, r As Long, i As Long, nm As String, y As Long, m As Long, d As Long, rs As String, kd As Long, k0 As Long, per As Boolean, pv() As Double, yr As Long, guess As Boolean, p As Variant, tot As Long, outA() As Variant, o As Long, kn As Object, b() As Variant, hd() As Variant, rw() As Long, cw() As Long, dated As Boolean, nD As Long, nA As Long, lst As String, cel As Object, first As Boolean
    DnSheets = True
    Set w0 = ActiveSheet
    If TypeName(w0) <> "Worksheet" Then Exit Function
    If InStr(w0.Name, T2(" (düz)", " (tidy)")) > 0 Or InStr(w0.Name, T2(" (temiz)", " (clean)")) > 0 Then Exit Function
    Set wb = w0.Parent
    If wb.Worksheets.Count < 2 Or wb.Worksheets.Count > 60 Then Exit Function
    key = DnSheetKey(w0, h)
    If Len(key) = 0 Then Exit Function
    ReDim sh(1 To wb.Worksheets.Count)
    ReDim hr(1 To wb.Worksheets.Count)
    For i = 1 To wb.Worksheets.Count
        Set ws = wb.Worksheets(i)
        k = ""
        If ws.Visible = -1 And InStr(ws.Name, T2(" (düz)", " (tidy)")) = 0 And InStr(ws.Name, T2(" (temiz)", " (clean)")) = 0 Then k = DnSheetKey(ws, h)
        If k = key Then
            nS = nS + 1
            Set sh(nS) = ws
            hr(nS) = h
            tot = tot + ws.UsedRange.Rows.Count
            If nS <= 6 Then lst = lst & IIf(nS > 1, ", ", "") & ws.Name
        End If
    Next i
    If nS < 2 Or tot > 200000 Then Exit Function
    If nS > 6 Then lst = lst & "..."
    ' Sayfa adları dönem mi
    ReDim pv(1 To nS)
    per = True
    For i = 1 To nS
        kd = DzPeriod(sh(i).Name, y, m, d, rs)
        If i = 1 Then k0 = kd
        If kd = 0 Or kd = 2 Or kd <> k0 Then per = False
        If per Then
            If y = 0 Then
                If yr = 0 Then
                    For Each p In Split(DzWords(wb.Name), " ")
                        If Len(p) = 4 And Left$(p, 2) = "20" And DzDigits(CStr(p)) Then yr = CLng(p)
                    Next p
                    If yr = 0 Then
                        yr = Year(Date)
                        guess = True
                    End If
                End If
                y = yr
            End If
            pv(i) = DnSer(kd, y, m, d)
        End If
    Next i
    For i = 2 To nS
        If per And pv(i) = pv(1) Then per = False
    Next i
    nC = w0.UsedRange.Columns.Count
    ' Tabloda zaten tarih varsa dönem eklenmez
    a = w0.UsedRange.Value
    For c = 1 To nC
        nD = 0
        nA = 0
        For r = hr(1) + 1 To UBound(a, 1)
            If Not DzBlank(a(r, c)) And nA < 200 Then
                nA = nA + 1
                If VarType(a(r, c)) = vbDate Then nD = nD + 1
            End If
        Next r
        If nA > 0 Then
            If nD / nA >= 0.85 Then dated = True
        End If
    Next c
    If dated Then per = False
    If Not AskYesUI(T2("Bu kitapta aynı biçimde " & nS & " sayfa var: " & lst & "." & vbCrLf & vbCrLf & "Hepsi birlikte özetlensin mi? " & IIf(per, "Sayfa adlarındaki dönem Dönem sütununa yazılır, böylece aylar kıyaslanır. ", "") & "Senin sayfalarına dokunulmaz." & vbCrLf & "Hayır dersen yalnız bu sayfa özetlenir.", nS & " sheets in this workbook share the same layout: " & lst & "." & vbCrLf & vbCrLf & "Summarize them together? " & IIf(per, "The period in the sheet names becomes a Period column, so months can be compared. ", "") & "Your sheets are not touched." & vbCrLf & "Choose No to summarize only this sheet.")) Then Exit Function
    DnReset
    ReDim outA(1 To tot + 1, 1 To nC + 1)
    o = 1
    For i = 1 To nS
        a = sh(i).UsedRange.Value
        nR = UBound(a, 1) - hr(i)
        If nR >= 1 Then
            ReDim b(1 To nR, 1 To nC)
            ReDim hd(1 To nC)
            ReDim rw(1 To nR)
            ReDim cw(1 To nC)
            For c = 1 To nC
                hd(c) = DzTxt(a(hr(i), c))
                If Len(hd(c)) = 0 Then hd(c) = "Sütun " & c
                cw(c) = sh(i).UsedRange.Column + c - 1
                If i = 1 Then outA(1, c) = hd(c)
                For r = 1 To nR
                    b(r, c) = a(hr(i) + r, c)
                Next r
            Next c
            For r = 1 To nR
                rw(r) = sh(i).UsedRange.Row + hr(i) + r - 1
            Next r
            DzOutline b, nR, nC
            DnAudit b, nR, nC, hd, rw, cw, sh(i).Name & " / "
            Set kn = NewSet()
            DzKnown b, nR, nC, kn
            For r = 1 To nR
                If DnFill(b, r, nC) > 0 Then
                    If Not DzSub(b, r, nC, kn) Then
                        o = o + 1
                        For c = 1 To nC
                            outA(o, c) = b(r, c)
                        Next c
                        If per Then outA(o, nC + 1) = CDate(pv(i)) Else outA(o, nC + 1) = sh(i).Name
                    End If
                End If
            Next r
        End If
    Next i
    outA(1, nC + 1) = IIf(per, T2("Dönem", "Period"), T2("Sayfa", "Sheet"))
    If mDnBad > 0 Then Say DnSummary()
    nm = DzSheetName(wb, T2("Birleşik", "Combined"), T2(" (düz)", " (tidy)"))
    Set cel = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
    cel.Name = nm
    cel.Range(cel.Cells(1, 1), cel.Cells(tot + 1, nC + 1)).Value = outA
    For c = 1 To nC + 1
        If o > 1 Then
            If VarType(outA(2, c)) = vbDate Then cel.Range(cel.Cells(2, c), cel.Cells(o, c)).NumberFormat = OzDF()
        End If
    Next c
    cel.Range(cel.Cells(1, 1), cel.Cells(1, nC + 1)).Font.Bold = True
    cel.Activate
    cel.Range("A2").Select
End Function

' Sayfanın düz tablo başlığı (sade adlar); rapor biçimindeyse (yan yana dönem, iki satırlı başlık) boş döner
Private Function DnSheetKey(ByVal ws As Object, ByRef h As Long) As String
    Dim ur As Object, a As Variant, nR As Long, nC As Long, r As Long, c As Long, wd As Long, f As Long, np As Long, y As Long, m As Long, d As Long, rs As String, hd() As Variant
    If OzIsSheet(ws) Then Exit Function
    Set ur = ws.UsedRange
    nR = ur.Rows.Count
    nC = ur.Columns.Count
    If nR < 2 Or nC < 2 Or nC > 60 Then Exit Function
    If nR > 40 Then nR = 40
    a = ur.Resize(nR, nC).Value
    For r = 1 To nR
        f = DnFill(a, r, nC)
        If f > wd Then wd = f
    Next r
    h = 0
    For r = 1 To IIf(nR < 15, nR, 15)
        If h = 0 And DnFill(a, r, nC) > 0 Then
            If DzHeadRow(a, r, nC, wd) Then h = r
        End If
    Next r
    If h = 0 Or h >= nR Then Exit Function
    If DzJoin(a, h, h + 1, nC, hd) Then Exit Function
    For c = 1 To nC
        If DzPeriod(a(h, c), y, m, d, rs) > 0 Then np = np + 1
        DnSheetKey = DnSheetKey & "|" & Fold(DzTxt(a(h, c)))
    Next c
    If np >= 3 Then DnSheetKey = ""
End Function

' Dönemin ilk günü; kd 5: ISO haftasının pazartesisi
Private Function DnSer(ByVal kd As Long, ByVal y As Long, ByVal m As Long, ByVal d As Long) As Double
    Dim j As Double
    If kd = 5 Then
        j = CDbl(DateSerial(y, 1, 4))
        DnSer = j - Weekday(CDate(j), 2) + 1 + (m - 1) * 7
    Else
        DnSer = CDbl(DateSerial(y, m, d))
    End If
End Function
