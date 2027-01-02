' ---------- Rapor biçimindeki sayfayı düz tabloya çevirme ----------
' Kurallar tarayıcıdaki html/src/tidy.js ile aynıdır; birini değiştirince ötekini de değiştir.
' İki satır başlık, birleştirilmiş hücre, boş bırakılan tekrarlar ve yan yana dönemler. Kullanıcının sayfasına dokunulmaz:
' sonuç "<sayfa> (düz)" adlı yeni sayfaya yazılır.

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

' Sözcüklere ayrılmış sade metin: " ocak 2026 satis "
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

' Başlıktaki dönem. kd: 1 ay, 2 tarih, 3 çeyrek, 4 yıl, 5 hafta (mo = hafta numarası); 0 dönem değil. yr = 0: yıl yazmıyor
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
    ' Hafta 36, 36. Hafta, W36, 2026 Hafta 5
    For i = 0 To UBound(w)
        f = Fold(CStr(w(i)))
        If f = "hafta" Or f = "week" Or f = "wk" Then
            If i < UBound(w) Then
                If DzDigits(w(i + 1)) And Len(w(i + 1)) <= 2 Then q = CLng(w(i + 1))
            End If
            If q = 0 And i > 0 Then
                If DzDigits(w(i - 1)) And Len(w(i - 1)) <= 2 Then q = CLng(w(i - 1))
            End If
        ElseIf Left$(f, 1) = "w" And Len(f) >= 2 And Len(f) <= 3 Then
            If DzDigits(Mid$(f, 2)) Then q = CLng(Mid$(f, 2))
        End If
        If q > 0 Then Exit For
    Next i
    If q >= 1 And q <= 53 Then
        For i = 0 To UBound(w)
            f = Fold(CStr(w(i)))
            If Len(f) = 4 And DzDigits(f) And Left$(f, 2) = "20" Then
                yr = CLng(f)
            ElseIf f <> "hafta" And f <> "week" And f <> "wk" And f <> CStr(q) And f <> "w" & q And f <> "0" & q Then
                If Len(rest) > 0 Then rest = rest & " "
                rest = rest & w(i)
            End If
        Next i
        mo = q
        DzPeriod = 5
        Exit Function
    End If
    q = 0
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

' Bir satırın başlık olabilirliği: metinlerin çoğunluğu ya da artan yıl/tarih dizisi
Private Function DzHeadRow(ByRef a As Variant, ByVal r As Long, ByVal nC As Long, ByVal widest As Long) As Boolean
    Dim c As Long, fill As Long, tx As Long, ys As Long, ds As Long, oth As Long, last As Double, inc As Boolean, v As Variant, dr As Long, old As Boolean, cl As Long, ys2 As Long
    inc = True
    last = -1
    For c = 1 To nC
        v = a(r, c)
        If Not DzBlank(v) Then
            fill = fill + 1
            If DzTextCell(v) Then
                tx = tx + 1
                If Right$(Trim$(CStr(v)), 1) = ":" Then cl = cl + 1
            ElseIf DzNum(v) Then
                If v = dr + 1 Then dr = dr + 1
                If v = Int(v) And v >= 1850 And v <= 2100 Then
                    ys = ys + 1
                    If v < 1990 Then old = True
                Else
                    oth = oth + 1
                End If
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
    ' "Created Date: | 01.09.2019" gibi ölçüt satırı başlık değildir
    If cl > 0 And cl >= tx * 0.5 And fill < widest Then Exit Function
    If old And ys < 4 Then Exit Function
    ' İlk hücresi boş yıl başlığı: altındaki satırlarda ad olmalı
    If tx = 0 And DzBlank(a(r, 1)) Then
        For c = 1 To 6
            If r + c <= UBound(a, 1) Then
                For ys2 = 1 To IIf(nC < 6, nC, 6)
                    If DzTextCell(a(r + c, ys2)) Then tx = 1
                Next ys2
            End If
        Next c
    End If
    If tx >= fill * 0.7 Then
        DzHeadRow = True
    ElseIf tx > 0 And dr >= 20 And dr = oth And ys + ds = 0 Then
        ' 1, 2, 3 ... 31: gün başlıkları
        DzHeadRow = True
    ElseIf tx > 0 And inc And oth = 0 Then
        DzHeadRow = ((ys >= 2 And ds = 0) Or (ds >= 3 And ys = 0))
    End If
End Function

' Hücre metni: tarih başlığı da ada girebilsin
Private Function DzTxt(ByVal v As Variant) As String
    If DzBlank(v) Then Exit Function
    If VarType(v) = vbDate Then DzTxt = Format$(v, "yyyy-mm-dd") Else DzTxt = CleanSpaces(CStr(v))
End Function

' İki satırlı başlık: hd dizisine birleşik adları yazar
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

' Başlık sanılan satır aslında veri mi? Sayı sütununda sayı, tarih sütununda tarih, kod sütununda aynı kalıpta kod varsa veridir.
' Yıl ve ardışık gün başlıkları başlık sayılır. Kural Kıyas (web/js/core.js headless) ve ShiftFlow ile aynıdır.
Private Function DzNoHead(ByRef a As Variant, ByRef map() As Long, ByVal h As Long, ByVal n As Long, ByVal nC As Long) As Boolean
    Dim c As Long, i As Long, v As Variant, x As Variant, nn As Long, nd As Long, ns As Long, na As Long, ny As Long, hit As Long, nums As Long, last As Double, okRun As Boolean
    okRun = True
    For c = 1 To nC
        v = a(map(h), c)
        If DzNum(v) Then
            nums = nums + 1
            If v <> Int(v) Then okRun = False
            If nums > 1 Then
                If v <> last + 1 Then okRun = False
            End If
            last = v
        End If
    Next c
    If nums < 3 Then okRun = False
    For c = 1 To nC
        v = a(map(h), c)
        If Not DzBlank(v) Then
            nn = 0
            nd = 0
            ns = 0
            na = 0
            ny = 0
            For i = h + 1 To IIf(n < h + 200, n, h + 200)
                x = a(map(i), c)
                If Not DzBlank(x) Then
                    na = na + 1
                    If DzNum(x) Then
                        nn = nn + 1
                        If x >= 1900 And x <= 2100 Then ny = ny + 1
                    ElseIf VarType(x) = vbDate Then
                        nd = nd + 1
                    ElseIf DzShape(x) = DzShape(v) Then
                        ns = ns + 1
                    End If
                End If
            Next i
            If na >= 2 Then
                If nn >= na * 0.9 Then
                    If Not DzNum(v) Then Exit Function
                    If okRun Then Exit Function
                    If v = Int(v) And v >= 1900 And v <= 2100 And ny < na * 0.5 Then Exit Function
                    hit = hit + 1
                ElseIf nd >= na * 0.9 Then
                    If VarType(v) <> vbDate Then Exit Function
                    hit = hit + 1
                ElseIf ns >= na * 0.8 And VarType(v) = vbString Then
                    If CStr(v) Like "*[0-9]*" Then hit = hit + 1
                End If
            End If
        End If
    Next c
    DzNoHead = (hit > 0)
End Function

' "K001" ve "K17" aynı kalıp: harf öbeği A, rakam öbeği 9
Private Function DzShape(ByVal v As Variant) As String
    Dim i As Long, ch As String, k As String, o As String
    If VarType(v) <> vbString Then Exit Function
    For i = 1 To Len(v)
        ch = Mid$(v, i, 1)
        If ch >= "0" And ch <= "9" Then
            k = "9"
        ElseIf LCase$(ch) <> UCase$(ch) Then
            k = "A"
        Else
            k = ch
        End If
        If Right$(o, 1) <> k Or (k <> "A" And k <> "9") Then o = o & k
    Next i
    DzShape = o
End Function

' Etkin sayfa rapor biçimindeyse düz tablo sayfası önerir. Dönen değer: özet kurmaya devam edilsin mi
' Girintili adlar: her düzey ayrı, başlıksız sütunda; satırda yalnız biri dolu. İlk sütunda toplanır (tarayıcıdaki mergeIndent)
Private Function DzIndent(ByRef b As Variant, ByVal nR As Long, ByVal nC As Long, ByRef hd() As Variant) As Long
    Dim c As Long, r As Long, c1 As Long, c2 As Long, t As Long, bad As Boolean, k As Long, one As Long, two As Long, s As String
    For c = 1 To IIf(nC < 8, nC, 8)
        t = 0
        bad = False
        For r = 1 To nR
            If Not DzBlank(b(r, c)) Then
                If DzTextCell(b(r, c)) Then t = t + 1 Else bad = True
            End If
        Next r
        If Len(hd(c)) = 0 And t > 0 And Not bad Then
            If c1 = 0 Then c1 = c
            c2 = c
        ElseIf c1 > 0 Then
            Exit For
        End If
    Next c
    If c1 = 0 Or c2 <= c1 Then Exit Function
    For r = 1 To nR
        k = 0
        For c = c1 To c2
            If Not DzBlank(b(r, c)) Then k = k + 1
        Next c
        If k > 1 Then
            two = two + 1
        ElseIf k = 1 Then
            one = one + 1
        End If
    Next r
    If one = 0 Or two > one * 0.05 Then Exit Function
    For r = 1 To nR
        s = ""
        For c = c1 To c2
            If Not DzBlank(b(r, c)) Then s = s & IIf(Len(s) > 0, " · ", "") & Trim$(CStr(b(r, c)))
            b(r, c) = Empty
        Next c
        If Len(s) > 0 Then b(r, c1) = s
    Next r
    hd(c1) = T2("Kalem", "Item")
    DzIndent = c2 - c1 + 1
End Function

' "2023/24", "2023-24", "2023/2024": öğretim yılının başladığı yıl, değilse 0. Dipnot numarası yapışabilir (2020/214)
Private Function DzSchool(ByVal v As Variant) As Long
    Dim s As String, y As Long, e As String
    If VarType(v) <> vbString Then Exit Function
    s = Trim$(CStr(v))
    If Len(s) < 7 Or Len(s) > 9 Then Exit Function
    If InStr("/-", Mid$(s, 5, 1)) = 0 Then Exit Function
    If Not DzDigits(Left$(s, 4)) Or Not DzDigits(Mid$(s, 6)) Then Exit Function
    y = CLng(Left$(s, 4))
    If y < 1900 Or y > 2100 Then Exit Function
    e = Mid$(s, 6)
    If Left$(e, 2) = Right$("0" & ((y + 1) Mod 100), 2) Or Left$(e, 4) = CStr(y + 1) Then DzSchool = y
End Function
Private Function DzSchoolCols(ByRef b As Variant, ByVal nR As Long, ByVal nC As Long, ByRef hd() As Variant) As String
    Dim c As Long, r As Long, n As Long, k As Long, y As Long, y1 As Long, two As Boolean
    For c = 1 To nC
        n = 0
        k = 0
        y1 = 0
        two = False
        For r = 1 To nR
            If Not DzBlank(b(r, c)) Then
                n = n + 1
                y = DzSchool(b(r, c))
                If y > 0 Then
                    k = k + 1
                    If y1 = 0 Then y1 = y
                    If y <> y1 Then two = True
                End If
                If n >= 40 And k < n * 0.5 Then Exit For
            End If
        Next r
        If two And k >= n * 0.85 Then
            For r = 1 To nR
                y = DzSchool(b(r, c))
                If y > 0 Then b(r, c) = DateSerial(y, 1, 1)
            Next r
            DzSchoolCols = DzSchoolCols & IIf(Len(DzSchoolCols) > 0, ", ", "") & hd(c)
        End If
    Next c
End Function

' 7:30 ya da saat biçimli hücre: dakika; değilse -1
Private Function DzClock(ByVal v As Variant, ByVal tf As Boolean) As Double
    Dim w As Variant, i As Long
    DzClock = -1
    If VarType(v) = vbString Then
        w = Split(Trim$(CStr(v)), ":")
        If UBound(w) < 1 Or UBound(w) > 2 Then Exit Function
        For i = 0 To UBound(w)
            If Not DzDigits(CStr(w(i))) Or Len(w(i)) > 4 Then Exit Function
            If i > 0 Then
                If Len(w(i)) <> 2 Then Exit Function
                If CLng(w(i)) > 59 Then Exit Function
            End If
        Next i
        DzClock = CDbl(w(0)) * 60 + CDbl(w(1))
        If UBound(w) = 2 Then DzClock = DzClock + CDbl(w(2)) / 60
        DzClock = Int(DzClock * 100 + 0.5) / 100
    ElseIf tf Then
        If CDbl(v) >= 0 And CDbl(v) < 366 Then DzClock = Int(CDbl(v) * 144000 + 0.5) / 100
    End If
End Function
Private Function DzStarts(ByVal words As String, ByVal list As String) As Boolean
    Dim w As Variant
    For Each w In Split(list, "|")
        If InStr(words, " " & w) > 0 Then DzStarts = True
    Next w
End Function
' Süreler dakikaya çevrilir. Başlangıç, bitiş gibi günün saati olan sütunlara dokunulmaz (tarayıcıdaki durationCols)
Private Function DzDurations(ByVal ws As Object, ByRef b As Variant, ByVal nR As Long, ByVal nC As Long, ByRef hd() As Variant, ByRef rw() As Long, ByRef cw() As Long) As String
    Dim c As Long, r As Long, n As Long, k As Long, tf As Boolean, t As String, f As String, seen As Boolean
    mDzClk = "|"
    For c = 1 To nC
        n = 0
        k = 0
        tf = False
        seen = False
        For r = 1 To nR
            If Not DzBlank(b(r, c)) Then
                If Not seen Then
                    seen = True
                    If VarType(b(r, c)) <> vbString Then
                        f = LCase$(CStr(ws.Cells(rw(r), cw(c)).NumberFormat))
                        tf = (InStr(f, "h") > 0 And InStr(f, ":") > 0 And InStr(f, "y") = 0 And InStr(f, "d") = 0)
                        If Not tf Then Exit For
                    ElseIf InStr(CStr(b(r, c)), ":") = 0 Then
                        Exit For
                    End If
                End If
                n = n + 1
                If VarType(b(r, c)) = vbString Or DzNum(b(r, c)) Or VarType(b(r, c)) = vbDate Then
                    If DzClock(b(r, c), tf) >= 0 Then k = k + 1
                End If
            End If
        Next r
        If n > 0 And k >= n * 0.85 Then
            t = DzWords(CStr(hd(c)))
            If DzStarts(t, "sure|duration|mesai|calisma") Or Not DzStarts(t, "saat|baslangic|bitis|giris|cikis|start|end|time|clock|varis|kalkis") Then
                For r = 1 To nR
                    If Not DzBlank(b(r, c)) Then
                        If VarType(b(r, c)) = vbString Or DzNum(b(r, c)) Or VarType(b(r, c)) = vbDate Then
                            If DzClock(b(r, c), tf) >= 0 Then b(r, c) = DzClock(b(r, c), tf)
                        End If
                    End If
                Next r
                DzDurations = DzDurations & IIf(Len(DzDurations) > 0, ", ", "") & hd(c)
                hd(c) = hd(c) & T2(" (dk)", " (min)")
            Else
                ' Günün saati: düz sayfada saat olarak kalır (Excel yazıyı ya da saati çıplak 0,80 yapmasın); özet ölçü saymaz (ClockCol)
                mDzClk = mDzClk & hd(c) & "|"
                For r = 1 To nR
                    If VarType(b(r, c)) = vbString Then
                        If DzClock(b(r, c), False) >= 0 And DzClock(b(r, c), False) < 1440 Then b(r, c) = DzClock(b(r, c), False) / 1440
                    End If
                Next r
            End If
        End If
    Next c
End Function

' Her satırı ayrı bir gösterge olan tablo (gelir, gider, kâr, oran): satırlar birbiriyle toplanmaz (tarayıcıdaki isIndicator)
Private Function DzIndicator(ByRef b As Variant, ByVal nR As Long, ByVal nC As Long, ByVal lc As Long, ByRef use() As Boolean, ByVal known As Object) As Boolean
    Dim r As Long, c As Long, i As Long, n As Long, w As Long, seen As Object, f As String, x() As Double, m As Long, small As Boolean, large As Boolean, mw As Variant, hit As Boolean
    Set seen = NewSet()
    For r = 1 To nR
        If Not DzSub(b, r, nC, known) Then
            If VarType(b(r, lc)) <> vbString Then Exit Function
            f = Fold(CStr(b(r, lc)))
            If Len(f) = 0 Then Exit Function
            If IndexGet(seen, f) > 0 Then Exit Function
            IndexPut seen, f, 1
            n = n + 1
            If n > 60 Then Exit Function
            hit = (InStr(f, "%") > 0)
            f = DzWords(f)
            For Each mw In Split("total|toplam|net|gross|brut|oran|orani|ratio|rate|ortalama|average|margin|marj|marji|profit|kari|kar|income|revenue|gelir|gelirleri|gider|giderleri|maliyet|maliyeti|cost|costs|expense|expenses|index|endeks|per|basina|proportion|share|pay|payi", "|")
                If InStr(f, " " & mw & " ") > 0 Then hit = True
            Next mw
            If hit Then w = w + 1
            m = 0
            ReDim x(1 To nC)
            For c = 1 To nC
                If use(c) Then
                    If DzNum(b(r, c)) Then
                        If b(r, c) <> 0 Then
                            m = m + 1
                            x(m) = Abs(CDbl(b(r, c)))
                        End If
                    End If
                End If
            Next c
            If m > 0 Then
                QuickSortD x, 1, m
                i = m \ 2 + 1
                If x(i) < 1 Then small = True
                If x(i) >= 100 Then large = True
            End If
        End If
    Next r
    If n < 2 Then Exit Function
    DzIndicator = (w >= 2 And w >= n * 0.25) Or (small And large)
End Function

Public Function OzDuz() As Boolean
    Dim ws As Object, ur As Object, a As Variant, nR As Long, nC As Long, r As Long, c As Long, n As Long, mrg As Boolean, nMrg As Long, cel As Object, ma As Object
    Dim map() As Long, h As Long, widest As Long, fl As Long, hd() As Variant, joined As Boolean, first As Long, above As String, b As Variant, i As Long, k As Long
    Dim kd() As Long, py() As Long, pm() As Long, pd() As Long, rs() As String, cnt(1 To 5) As Long, kn As Long, y As Long, m As Long, d As Long, s As String
    Dim nOut As Long, msg As String, why As String, outA As Variant, oC As Long, nm As String, rn() As Long, cn() As Long, spl As Boolean, spW As String, rb() As Long, rw() As Long, cw() As Long, cv() As String, curX As Boolean, b2() As Variant, w As Variant, dc As Long, nC0 As Long, gl() As String, nPar As Long, nDrp As Long, big As Boolean, noHd As Boolean, nErr As Long, errL As String, ec As Long, nInd As Long, schL As String, durL As String
    OzDuz = True
    mDzErr = ""
    Set ws = ActiveSheet
    If TypeName(ws) <> "Worksheet" Then Exit Function
    If InStr(ws.Name, T2(" (düz)", " (tidy)")) > 0 Or OzIsSheet(ws) Or Left$(ws.Name, 5) = "Panom" Then Exit Function
    Set ur = ws.UsedRange
    nR = ur.Rows.Count
    nC = ur.Columns.Count
    If nR < 3 Or nC < 2 Or nC > 400 Or CDbl(nR) * nC > 3000000# Then Exit Function
    a = ur.Value
    ' Birleştirilmiş hücre: metin alttaki satırlara da yazılır (sayı yayılmaz, yoksa toplam katlanır)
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
    r = 0
    c = 0
    On Error Resume Next
    r = ActiveCell.Row - ur.Row + 1
    c = ActiveCell.Column - ur.Column + 1
    Err.Clear
    On Error GoTo 0
    spl = DnSplit(a, nR, nC, rn, cn, r, c, spW)
    ' Boş satırlar atlanır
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
    For i = 1 To IIf(n < 25, n, 25)
        If DzHeadRow(a, map(i), nC, widest) Then
            h = i
            Exit For
        End If
    Next i
    If h > 0 Then
        noHd = DzNoHead(a, map, h, n, nC)
    Else
        ' Hiçbir satır başlığa benzemiyor: üstteki dar satırlar (rapor adı) atlanır
        k = 1
        Do While k < n
            fl = 0
            For c = 1 To nC
                If Not DzBlank(a(map(k), c)) Then fl = fl + 1
            Next c
            If fl >= widest * 0.6 Then Exit Do
            k = k + 1
        Loop
        If k < n Then noHd = DzNoHead(a, map, k, n, nC)
        If Not noHd Then Exit Function
        h = k
    End If
    If noHd Then
        ' Başlıksız liste: ilk satır da veridir. Üstünde aynı genişlikte satır varsa onlar da
        Do While h > 1
            fl = 0
            For c = 1 To nC
                If Not DzBlank(a(map(h - 1), c)) Then fl = fl + 1
            Next c
            If fl < widest * 0.6 Then Exit Do
            h = h - 1
        Loop
        h = h - 1
    End If
    If h > 1 And Not noHd Then joined = DzJoin(a, map(h - 1), map(h), nC, hd)
    first = h
    If joined Then
        first = h - 1
    ElseIf h < n And Not noHd Then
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
            If Not noHd Then hd(c) = DzTxt(a(map(h), c))
        Next c
    End If
    n = DnFootEnd(a, map, h, n, nC)
    If n - h < 1 Then Exit Function
    ' Gövde
    ReDim b(1 To n - h, 1 To nC)
    ReDim rb(1 To n - h)
    ReDim rw(1 To n - h)
    ReDim cw(1 To nC)
    For c = 1 To nC
        If cn(c) > 0 Then cw(c) = ur.Column + cn(c) - 1 Else cw(c) = 1
    Next c
    For i = h + 1 To n
        rb(i - h) = rn(map(i))
        rw(i - h) = ur.Row + rb(i - h) - 1
        For c = 1 To nC
            b(i - h, c) = a(map(i), c)
        Next c
    Next i
    nR = n - h
    ' #YOK, #BAŞV! gibi hata hücreleri: toplamı bozar ya da sessizce eksiltir; hangi sütunda ve satırda olduğu söylenir
    For c = 1 To nC
        ec = 0
        s = ""
        For r = 1 To nR
            If IsError(b(r, c)) Then
                ec = ec + 1
                If ec <= 5 Then s = s & IIf(ec > 1, ", ", "") & rw(r)
                b(r, c) = Empty
            End If
        Next r
        If ec > 0 Then
            nErr = nErr + ec
            errL = errL & IIf(Len(errL) > 0, "; ", "") & IIf(Len(hd(c)) > 0, hd(c), T2("Sütun ", "Column ") & c) & ": " & ec & T2(" hücre (satır ", " cells (row ") & s & IIf(ec > 5, ", ...", "") & ")"
        End If
    Next c
    s = ""
    nInd = DzIndent(b, nR, nC, hd)
    k = DzOutline(b, nR, nC)
    If Not mDnOnly Then
        schL = DzSchoolCols(b, nR, nC, hd)
        durL = DzDurations(ws, b, nR, nC, hd, rw, cw)
    End If
    For c = 1 To nC
        If Len(hd(c)) = 0 Then
            For r = 1 To nR
                If Not DzBlank(b(r, c)) Then
                    hd(c) = T2("Sütun ", "Column ") & c
                    Exit For
                End If
            Next r
        End If
    Next c
    If Not mDnOnly Then DnReset
    DnAudit b, nR, nC, hd, rw, cw, ""
    nC0 = nC
    If Not mDnOnly Then
        nPar = mNPar
        nDrp = mNDrp
        DnCompact b, nR, nC, rb, rw, gl
        curX = DnCurrency(ur, b, nR, nC, rb, cn, cv)
        If nPar > 0 Then
            ' Üst satırın adı ayrı sütun olur
            ReDim b2(1 To nR, 1 To nC + 1)
            For r = 1 To nR
                For c = 1 To nC
                    b2(r, c) = b(r, c)
                Next c
                b2(r, nC + 1) = gl(r)
            Next r
            b = b2
            nC = nC + 1
            ReDim Preserve hd(1 To nC)
            hd(nC) = T2("Grup", "Group")
            ReDim Preserve cw(1 To nC)
            cw(nC) = 1
        End If
    End If
    ' Dönem sütunları
    ReDim kd(1 To nC)
    ReDim py(1 To nC)
    ReDim pm(1 To nC)
    ReDim pd(1 To nC)
    ReDim rs(1 To nC)
    For c = 1 To nC
        big = False
        If Not joined And Not noHd And c <= nC0 Then big = (VarType(a(map(h), c)) = vbDate)
        If big Then kd(c) = DzPeriod(a(map(h), c), y, m, d, s) Else kd(c) = DzPeriod(hd(c), y, m, d, s)
        py(c) = y
        pm(c) = m
        pd(c) = d
        rs(c) = s
        If kd(c) > 0 Then cnt(kd(c)) = cnt(kd(c)) + 1
    Next c
    ' 1..31 gün başlıkları: ay ve yıl üst satırlardan, sayfa ya da dosya adından
    dc = 0
    For c = 1 To nC
        If CStr(hd(c)) = CStr(dc + 1) Then dc = dc + 1
    Next c
    If dc >= 20 Then
        m = 0
        y = 0
        For Each w In Split(Trim$(DzWords(above)), " ")
            If m = 0 Then m = DzMonth(CStr(w))
            If Len(w) = 4 And Left$(w, 2) = "20" And DzDigits(CStr(w)) Then y = CLng(w)
        Next w
        If m > 0 Then
            If y = 0 Then y = Year(Date)
            For c = 1 To nC
                If DzDigits(CStr(hd(c))) And Len(hd(c)) <= 2 Then
                    If Month(DateSerial(y, m, CLng(hd(c)))) = m Then
                        kd(c) = 2
                        py(c) = y
                        pm(c) = m
                        pd(c) = CLng(hd(c))
                        rs(c) = ""
                        cnt(2) = cnt(2) + 1
                    End If
                End If
            Next c
        End If
    End If
    kn = 1
    For i = 2 To 5
        If cnt(i) > cnt(kn) Then kn = i
    Next i
    If cnt(kn) > 0 Then DnAuditRows b, nR, nC, hd, kd, kn, rs, rw, cw
    If mDnOnly Then Exit Function
    If mDnBad > 0 Then Say DnSummary() & vbCrLf & T2("Özet, raporda yazan toplamı değil satırların kendisini kullanır.", "The summary uses the rows themselves, not the totals written in the report.")
    If curX Then
        ' Para birimi ayrı sütuna
        ReDim b2(1 To nR, 1 To nC + 1)
        For r = 1 To nR
            For c = 1 To nC
                b2(r, c) = b(r, c)
            Next c
            If Len(cv(r)) > 0 Then b2(r, nC + 1) = cv(r)
        Next r
        b = b2
        nC = nC + 1
        ReDim Preserve hd(1 To nC)
        hd(nC) = T2("Para birimi", "Currency")
        ReDim Preserve kd(1 To nC)
        ReDim Preserve py(1 To nC)
        ReDim Preserve pm(1 To nC)
        ReDim Preserve pd(1 To nC)
        ReDim Preserve rs(1 To nC)
    End If
    If cnt(kn) > 0 Then nOut = DzWide(b, nR, nC, hd, kd, py, pm, pd, rs, kn, above, outA, oC, why)
    If nOut = 0 Then nOut = DnSurvey(b, nR, nC, hd, outA, oC, why)
    If nOut = 0 Then
        If Not joined And nMrg = 0 And k = 0 And Not spl And Not curX And Not noHd And nErr = 0 And nPar + nDrp + nInd = 0 And Len(schL) + Len(durL) = 0 Then Exit Function
        nOut = DzPlain(b, nR, nC, hd, outA, oC)
    End If
    If noHd Then why = why & IIf(Len(why) > 0, "; ", "") & T2("başlık satırı yok, sütunlar numaralandırılacak ve ilk satır da sayılacak", "there is no header row, so columns will be numbered and the first row will be counted")
    If nErr > 0 Then why = why & IIf(Len(why) > 0, "; ", "") & T2("hata veren hücreler boş bırakılacak ve toplama girmeyecek: " & errL, "cells with errors will be left blank and out of the total: " & errL)
    If joined Then why = T2("iki satırlı başlık birleştirilecek", "the two-row heading will be joined") & IIf(Len(why) > 0, "; ", "") & why
    If nMrg + k > 0 Then why = why & IIf(Len(why) > 0, "; ", "") & T2("birleştirilmiş ya da boş bırakılan " & (nMrg + k) & " hücre doldurulacak", (nMrg + k) & " merged or blank cells will be filled")
    If nInd > 0 Then why = why & IIf(Len(why) > 0, "; ", "") & T2(nInd & " sütuna yayılmış kalem adları tek sütunda toplanacak", "item names spread over " & nInd & " columns will be gathered in one column")
    If Len(schL) > 0 Then why = why & IIf(Len(why) > 0, "; ", "") & T2("öğretim yılları başladıkları yılın tarihine çevrilecek (" & schL & ")", "school years will become dates in the year they start (" & schL & ")")
    If Len(durL) > 0 Then why = why & IIf(Len(why) > 0, "; ", "") & T2("saat biçimindeki süreler dakikaya çevrilecek (" & durL & ")", "durations written as hours will be converted to minutes (" & durL & ")")
    If nPar > 0 Then why = why & IIf(Len(why) > 0, "; ", "") & T2("altındaki satırların toplamı olan " & nPar & " satır iki kez sayılmasın diye çıkarılacak", nPar & " rows that are sums of the rows below them will be left out to avoid double counting")
    If nDrp > 0 Then why = why & IIf(Len(why) > 0, "; ", "") & T2(nDrp & " ek toplam satırı alınmayacak", nDrp & " extra total rows will be left out")
    If spl Then why = why & IIf(Len(why) > 0, "; ", "") & spW
    If curX Then why = why & IIf(Len(why) > 0, "; ", "") & T2("para birimi ayrı sütuna yazılacak", "the currency will go into its own column")
    msg = T2("Bu sayfa rapor biçiminde: " & why & "." & vbCrLf & vbCrLf & "Özet doğru çıksın diye yeni bir sayfada düz tablo kurulsun mu? Senin sayfana dokunulmaz.", "This sheet is laid out as a report: " & why & "." & vbCrLf & vbCrLf & "Build a plain table on a new sheet so the summary is right? Your sheet is not touched.")
    If Not AskYesUI(msg) Then Exit Function
    nm = DzSheetName(ws.Parent, ws.Name, T2(" (düz)", " (tidy)"))
    Set cel = ws.Parent.Worksheets.Add(After:=ws)
    cel.Name = nm
    ' Metin metin kalır: düz yazılan "012" 12, "1E5" 100000, 18 haneli barkod 3,869E+17 olur, kodlar birleşirdi (gerçek Excel, 2 Ocak 2027)
    cel.Range(cel.Cells(1, 1), cel.Cells(nOut, oC)).Value = KeepText(outA)
    For c = 1 To oC
        If nOut > 1 Then
            If VarType(outA(2, c)) = vbDate Then cel.Range(cel.Cells(2, c), cel.Cells(nOut, c)).NumberFormat = OzDF()
            If InStr(mDzClk, "|" & outA(1, c) & "|") > 0 Then cel.Range(cel.Cells(2, c), cel.Cells(nOut, c)).NumberFormat = "hh:mm"
        End If
    Next c
    cel.Range(cel.Cells(1, 1), cel.Cells(1, oC)).Font.Bold = True
    If nErr > 0 Then mDzErr = T2("Toplam eksik: hata veren hücreler sayılmadı. " & errL, "The total is incomplete: cells with errors were not counted. " & errL)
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

' İlk sütunlarda yalnız grubun ilk satırında yazan değer alta yayılır; doldurulan hücre sayısı döner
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

' Yalnız başlığı ve boşlukları düzelen tablo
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

' Alt toplam satırı: "Toplam", "Genel Toplam" ya da önündeki ad tabloda değer olarak geçen "Marmara Toplamı"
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
    Dim s1 As String, s2 As String, k As Long
    k = DnLabel(b, r, nC, kn, s1, s2)
    DzSub = (k >= 1 And k <= 3)
End Function

' Yan yana dönemler: her dönem ayrı satır. Uygun değilse 0
Private Function DzWide(ByRef b As Variant, ByVal nR As Long, ByVal nC As Long, ByRef hd() As Variant, ByRef kd() As Long, ByRef py() As Long, ByRef pm() As Long, ByRef pd() As Long, ByRef rs() As String, ByVal kn As Long, ByVal above As String, ByRef outA As Variant, ByRef oC As Long, ByRef why As String) As Long
    Dim c As Long, r As Long, i As Long, j As Long, nn As Long, nu As Long, use() As Boolean, yr As Long, guess As Boolean, w As Variant, need As Boolean
    Dim per() As Double, nP As Long, x As Double, meas() As String, nM As Long, at() As Long, cntM As Long, keep() As Boolean, drop As String, a As Long, t As String, live As Boolean, cut As Long
    Dim known As Object, n As Long, k As Long, hit As Boolean, nKeep As Long, dn As String, lastM As Long, add As Long, mw As Variant, ind As Boolean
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
    ' Yıl yazmıyorsa üst satırlardan, sayfa ya da dosya adından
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
    ' Ölçüler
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
    ' Kasım, Aralık, Ocak: yıl döner; her ölçünün kendi sırasına bakılır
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
            x = DnSer(kd(c), py(c), pm(c), pd(c))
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
                    x = DnSer(kd(c), py(c), pm(c), pd(c))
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
            meas(i) = T2("Değer", "Value")
            If nM = 1 Then
                For Each mw In Array("Satış", "Ciro", "Adet", "Miktar", "Gider", "Maliyet", "Stok", "Üretim", "Sevkiyat", "Tutar", "Bütçe", "Gelir", "Kâr", "Toplama", "Sipariş", "Sales", "Revenue", "Quantity", "Cost", "Stock", "Output", "Budget")
                    If InStr(DzWords(above), DzWords(CStr(mw))) > 0 Then
                        meas(i) = CStr(mw)
                        Exit For
                    End If
                Next mw
            End If
        End If
    Next i
    ' Satır toplamı gibi sayılar her aya tekrar yazılırsa katlanır: alınmaz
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
    ' Sondaki boş ya da hep sıfır dönemler henüz yaşanmamış aylardır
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
    If nKeep = 1 And nM = 1 And mDnOk = 0 And mNPar = 0 Then
        For c = 1 To nC
            If keep(c) Then
                If DzIndicator(b, nR, nC, c, use, known) Then
                    t = DzWords(CStr(hd(c)))
                    If Right$(t, 10) <> " gosterge " And Right$(t, 11) <> " indicator " Then hd(c) = hd(c) & T2(" (gösterge)", " (indicator)")
                    ind = True
                End If
            End If
        Next c
    End If
    oC = nKeep + 1 + nM
    ReDim outA(1 To nR * nP + 1, 1 To oC)
    k = 0
    For c = 1 To nC
        If keep(c) Then
            k = k + 1
            outA(1, k) = hd(c)
        End If
    Next c
    dn = T2("Dönem", "Period")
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
    why = T2("yan yana duran " & (nP + cut) & " dönem satırlara çevrilecek", (nP + cut) & " side-by-side periods will become rows")
    If guess Then why = why & T2(" (yıl yazmıyor, " & yr & " sayılacak)", " (no year given, " & yr & " assumed)")
    If ind Then why = why & T2("; her satır ayrı bir gösterge olduğu için satırlar birbiriyle toplanmayacak", "; each row is a separate indicator, so rows will not be added together")
    If Len(drop) > 0 Then why = why & T2("; iki kez sayılmaması için alınmayacak sütun: " & drop, "; left out to avoid double counting: " & drop)
    DzWide = n
End Function
