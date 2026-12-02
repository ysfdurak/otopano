' ---------- Sütun seçimi: önce değer, sonra başlık ----------
' Hazır panolar ve raporlar sütun seçerken iki kaynağa birlikte bakar (tarayıcı sürümündeki rolepick.js ile aynı kural):
' 1) Değer: rol verinin kendisinden çıkar (OzRoles: ana ölçü, plan/hedef, miktar, stok değeri, kırılım gücü, kalem).
' 2) Başlık: kelime ipucu yalnız değeri aynı role uyan adaylar arasında sırayı belirler ya da
'    değer kontrolü tek başına yetmediğinde daha gevşek bir değer kontrolünü yeterli kılar.
' Başlık tek başına bir sütunu seçtiremez.

' Rolleri bir kez hesaplar (aynı tablo için yeniden hesaplamaz)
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

' Aday dizisinden: ipucu kelimeleri öncelik sırasıyla; hiçbiri uymazsa ilk aday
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

' Ölçüleri büyüklüğe göre sıralı ekler (plan ve eşik hariç). role: money, qty, level, value
Private Sub RpMeasures(ByVal role As String, ByRef cand() As Long, ByRef n As Long)
    Dim c As Long, i As Long, j As Long, t As Long, ord() As Long, m As Long, lead As Long, ls As Double, sc() As Double, x As Double
    ReDim ord(1 To mPN)
    For c = 1 To mPN
        If mPKind(c) = K_NUM And mPUniq(c) > 1 And Not RpIsRef(c) Then
            m = m + 1
            ord(m) = c
        End If
    Next c
    ' Tarayıcıdaki rankColumns ile aynı sıra: değer puanı (rol, büyüklük), başlık en çok +3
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
            ' Ana ölçü ve onunla aynı büyüklükte (toplamı en az onda biri) toplanan ölçüler; başlık ipucu yalnız bunlar arasında seçer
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

' role: group (az değerli, ana ölçüyü en iyi açıklayan), entity (çok değerli kalem), status (2-8 değer)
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

' Plan / hedef: değerden (OzRoles). Değer yetmezse adı plan gibi olan sütun gevşek değer kontrolünü geçerse.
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

' Yaş: tam sayı, 14-80 arası, ortalama 20-60; adı yaş ise 0-120 yeter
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

' Hazır pano ve raporların değer rolleri: ölçü|kırılım
Public Function RpRoleOf(ByVal id As String) As String
    Select Case id
        Case "satis", "musteri", "proje", "satinalma": RpRoleOf = "money|entity"
        Case "operasyon", "uretim": RpRoleOf = "qty|group"
        Case "ik": RpRoleOf = "level|group"
        Case "stok": RpRoleOf = "value|entity"
        Case Else: RpRoleOf = "money|group"
    End Select
End Function

' Ölçünün değer puanı (tarayıcıdaki rpMeasureScore + rankColumns ile aynı): rol, büyüklük; başlık en çok +3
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

' Kırılımları tarayıcıdaki rankColumns gibi sıralar: ana ölçüyü açıklama gücü (8,6,4,2) + az değerli olma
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
