Attribute VB_Name = "Otokat"
Option Explicit

Private mKB As Long
Private mRibTr As Collection
Private mKN As Long
Private mKC As Long
Private mNoDraw As Boolean
Private mKNote As String
Private mKOther As Boolean
Private mKAll As Long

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

' Listeye eklenecek bütün birleşimler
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
        Say "Tabloda bu grafik için uygun sütun yok: " & prompt
        Exit Function
    End If
    If n = 1 And Not allowCount Then
        If mPNames(idx(1)) = avoid Then
            Say "Bu grafik için iki farklı sütun gerekir."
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
    If allowCount Then s = s & "0 = Kayıt sayısı" & vbCrLf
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

Private Function K2Ask(ByRef sp As GSpec, ByVal id As String) As Boolean
    Dim nd As String, g As Long, ans As String
    nd = K2Need(id)
    sp.Kind = "k2"
    sp.K = id
    If K2AskMore(sp, id, nd, g) Then
        K2Ask = (g = 1)
        Exit Function
    End If
    Select Case nd
        Case "x", "xx2", "xd", "xnum", "xnum2"
            If Not PickCol(K_CAT, "Kategori sütunu?", False, "", sp.X) Then Exit Function
        Case "d", "dx2", "dnum2"
            If Not PickCol(K_DATE, "Tarih sütunu?", False, "", sp.X) Then Exit Function
        Case "il"
            g = GeoColumnFor(1)
            If g = 0 Then
                Say "Tabloda il adlarından oluşan sütun bulunamadı."
                Exit Function
            End If
            sp.X = mPNames(g)
        Case "num2"
            If Not PickCol(K_NUM, "Yatay eksen?", False, "", sp.X) Then Exit Function
            If Not PickCol(K_NUM, "Dikey eksen?", False, sp.X, sp.Y) Then Exit Function
            K2Ask = True
            Exit Function
    End Select
    If nd = "xx2" Or nd = "dx2" Then
        If Not PickCol(K_CAT, IIf(nd = "xx2", "İkinci kategori?", "Kırılım sütunu?"), False, sp.X, sp.X2) Then Exit Function
    ElseIf nd = "xd" Then
        If Not PickCol(K_DATE, "Tarih sütunu?", False, "", sp.X2) Then Exit Function
    End If
    Select Case nd
        Case "xnum", "xnum2", "num2g", "dnum2", "y"
            If Not PickCol(K_NUM, "Değer sütunu?", False, "", sp.Y) Then Exit Function
        Case Else
            If Not PickCol(K_NUM, "Değer sütunu?", True, "", sp.Y) Then Exit Function
    End Select
    If nd = "xnum2" Or nd = "num2g" Or nd = "dnum2" Then
        If Not PickCol(K_NUM, IIf(nd = "dnum2" Or id = "bubble" Or id = "dumbbell", "İkinci değer sütunu?", "Hedef sütunu?"), False, sp.Y, sp.Y2) Then Exit Function
    End If
    If Len(sp.Y) = 0 Then
        sp.Agg = "count"
    ElseIf K2SumOnly(id) Then
        sp.Agg = "sum"
    Else
        If Not AskTextUI("Hesap? 1 = Toplam, 2 = Ortalama", IIf(mPSum(ProfileIndex(sp.Y)), "1", "2"), ans) Then Exit Function
        sp.Agg = IIf(Trim$(ans) = "2", "mean", "sum")
    End If
    K2Ask = True
End Function

Public Sub K2Run(ByVal id As String)
    Dim sp As GSpec
    Dim missing As String, ans As Long
    If Not ProfileActive() Then Exit Sub
    ResetSpec sp
    If K2AutoSpec(sp, id, missing) Then
        ans = K2Confirm(K2SpecText(sp))
        If ans = vbCancel Then Exit Sub
        If ans = vbNo Then
            ResetSpec sp
            If Not K2Ask(sp, id) Then Exit Sub
        End If
    Else
        Say K2Label(id) & " için tabloda şu gerekli: " & missing & "."
        Exit Sub
    End If
    PlaceSpec sp
    K2FlushNote
End Sub

Public Sub K2RunBase(ByVal kind As String)
    Dim sp As GSpec, ans As String, g As Long, k As Long, d As Long, d2 As Long, t As Long, m As Long, m2 As Long, r As Long, need As String
    If Not ProfileActive() Then Exit Sub
    ResetSpec sp
    sp.Kind = kind
    d = BestCat(0)
    d2 = BestCat(d)
    t = FirstDateCol()
    m = BestMeasure()
    If m > 0 Then m2 = BestGoal(m)
    Select Case kind
        Case "line"
            If t = 0 Then need = "tarih sütunu"
            If t > 0 Then sp.X = mPNames(t)
            sp.Grain = "month"
            If t > 0 Then
                If mPMax(t) - mPMin(t) < 40 Then sp.Grain = "day"
            End If
        Case "bar", "share"
            If d = 0 Then need = "kategori sütunu"
            If d > 0 Then sp.X = mPNames(d)
        Case "heat"
            If d = 0 Or d2 = 0 Then need = "iki kategori sütunu"
            If Len(need) = 0 Then
                sp.X = mPNames(d)
                sp.X2 = mPNames(d2)
            End If
        Case "hist"
            If m = 0 Then need = "sayı sütunu"
            If m > 0 Then sp.X = mPNames(m)
        Case "scatter"
            If m = 0 Or m2 = 0 Then need = "iki sayı sütunu"
            If Len(need) = 0 Then
                sp.X = mPNames(m)
                sp.Y = mPNames(m2)
            End If
    End Select
    If Len(need) > 0 Then
        Say "Bu grafik için tabloda şu gerekli: " & need & "."
        Exit Sub
    End If
    If kind <> "hist" And kind <> "scatter" Then
        If m > 0 Then
            sp.Y = mPNames(m)
            sp.Agg = IIf(kind = "share" Or mPSum(m), "sum", "mean")
        Else
            sp.Agg = "count"
        End If
    End If
    r = K2Confirm(SpecText(sp))
    If r = vbCancel Then Exit Sub
    If r = vbYes Then
        PlaceSpec sp
        Exit Sub
    End If
    ResetSpec sp
    sp.Kind = kind
    Select Case kind
        Case "line"
            If Not PickCol(K_DATE, "Tarih sütunu?", False, "", sp.X) Then Exit Sub
            If Not PickCol(K_NUM, "Değer sütunu?", True, "", sp.Y) Then Exit Sub
            If Not AskTextUI("Zaman? 1 = Gün, 2 = Hafta, 3 = Ay, 4 = Çeyrek, 5 = Yıl", "3", ans) Then Exit Sub
            k = Val(ans)
            If k < 1 Or k > 5 Then k = 3
            sp.Grain = Array("day", "week", "month", "quarter", "year")(k - 1)
        Case "bar", "share"
            If Not PickCol(K_CAT, "Kategori sütunu?", False, "", sp.X) Then Exit Sub
            If Not PickCol(K_NUM, "Değer sütunu?", True, "", sp.Y) Then Exit Sub
        Case "heat"
            If Not PickCol(K_CAT, "Satır sütunu?", False, "", sp.X) Then Exit Sub
            If Not PickCol(K_CAT, "Sütun başlığı olacak sütun?", False, sp.X, sp.X2) Then Exit Sub
            If Not PickCol(K_NUM, "Değer sütunu?", True, "", sp.Y) Then Exit Sub
        Case "hist"
            If Not PickCol(K_NUM, "Hangi sayı sütunu?", False, "", sp.X) Then Exit Sub
        Case "scatter"
            If Not PickCol(K_NUM, "Yatay eksen?", False, "", sp.X) Then Exit Sub
            If Not PickCol(K_NUM, "Dikey eksen?", False, sp.X, sp.Y) Then Exit Sub
    End Select
    If kind <> "hist" And kind <> "scatter" Then
        If Len(sp.Y) = 0 Then
            sp.Agg = "count"
        ElseIf kind = "share" Then
            sp.Agg = "sum"
        Else
            sp.Agg = IIf(mPSum(ProfileIndex(sp.Y)), "sum", "mean")
        End If
    End If
    PlaceSpec sp
End Sub

' Excel'in dolgulu haritası internet ister, kullanılmaz: il varsa kabarcık haritası, yoksa çubuk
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

Private Sub K2PivotChart(ByVal wb As Object, ByVal wsP As Object, ByVal wsH As Object, ByVal pc As Object, ByRef sp As GSpec, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal tname As String, ByVal title As String, ByVal cap2 As String, ByVal col As Long)
    Dim pt As Object, nd As String, multi As Boolean
    Set pt = pc.CreatePivotTable(TableDestination:=wsH.Cells(6, col), TableName:=tname)
    On Error Resume Next
    pt.ColumnGrand = False
    pt.RowGrand = False
    On Error GoTo 0
    nd = K2Need(sp.K)
    If nd = "d" Or nd = "dx2" Then
        pt.PivotFields("_" & GrainLabel(sp.Grain)).Orientation = 1
    Else
        pt.PivotFields(sp.X).Orientation = 1
    End If
    If nd = "xx2" Or nd = "dx2" Then
        pt.PivotFields(sp.X2).Orientation = 2
        multi = True
    End If
    AddMeasureField pt, sp, cap2
    If nd = "x" Or nd = "xx2" Then
        If Not mPOrd(ProfileIndex(sp.X)) Then SortTop pt, sp.X, cap2, mPUniq(ProfileIndex(sp.X))
    End If
    If sp.K = "rank" Then
        On Error Resume Next
        pt.PivotFields(sp.X).ClearAllFilters
        pt.PivotFields(sp.X).PivotFilters.Add Type:=1, DataField:=pt.DataFields(1), Value1:=10
        On Error GoTo 0
    End If
    If sp.K = "pie" Or sp.K = "donut" Then multi = True
    AddPivotChart wsP, pt, CLng(K2Def(sp.K)(5)), x, y, w, h, title, multi
    AttachSlicers wb, pt
    mLastPtName = pt.Name
End Sub

' ---------- Hesap formülleri ----------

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
    If ExpRef(xRef) Then
        CatCrit = xRef & "," & ExpCrit(cellAddr, 1) & "," & xRef & "," & ExpCrit(cellAddr, 2)
    Else
        CatCrit = xRef & ",""=""&" & cellAddr
    End If
End Function

' SUMIFS ve COUNTIFS "1E5" ölçütünü sayıya çevirir ve "10E4" yazan hücreyi de sayar: iki raf birbirinin toplamını alırdı. Kod sütununda ölçüt
' metin olarak aranır: joker hücreyi metin sayar, REPT uzunluğu sabitler. Harfsiz kodda (1200) da 12E2 yazan hücre dışarıda bırakılır
Private Function ExpCrit(ByVal cellAddr As String, ByVal part As Long) As String
    If part = 1 Then
        ExpCrit = "IF(ISNUMBER(SEARCH(""e""," & cellAddr & "))," & cellAddr & "&""*"",""=""&" & cellAddr & ")"
    Else
        ExpCrit = "IF(ISNUMBER(SEARCH(""e""," & cellAddr & ")),REPT(""?"",LEN(" & cellAddr & ")),""<>*e*"")"
    End If
End Function

Private Function ExpRef(ByVal xRef As String) As Boolean
    Dim c As Long
    If Not mAnyExp Then Exit Function
    For c = 1 To mPN
        If mPExp(c) Then
            If xRef = SrcRef(c) Then ExpRef = True
            If mOzNmN >= c Then
                If xRef = mOzNames(c) Then ExpRef = True
            End If
            If ExpRef Then Exit Function
        End If
    Next c
End Function

' ---------- Karışan etiketler ----------
' SUMIFS ve COUNTIFS ölçütü metin hücreyi de sayıya ya da tarihe çevirir, 15 haneden sonrasını atar, baştaki < > işaretini işleç, * ? ~ işaretini joker sayar:
' 012 ile 12, 1E5 ile 10E4, son hanesi farklı iki SSCC birbirinin toplamını alır. Formüller bilinen yoldan yazılır; sayfa bitince her etiketin ölçütü
' Excel'e saydırılır ve sütundaki gerçek sayısıyla karşılaştırılır. Tutan etiketin formülüne dokunulmaz. Tutmayanın çağrısı, kaynağa aynı aralıklarla bakan
' ve tam eşitlik arayan SUMPRODUCT'a çevrilir; sonucu VBA'nın kendi toplamını tutmazsa 1.3.6 formülü kalır ve not düşülür. Yardımcı sayfa ya da kopya yoktur: satır ekleme, silme ve sıralamayı Excel kendisi izler.

' İlk hatanın adımı, numarası ve açıklaması: "denetlenemedi" notunda yazar, gerçek Excel'deki neden buradan okunur
Private Sub TamIz(ByVal ad As String, ByVal no As Long, ByVal ac As String)
    If Len(mTamErr) > 0 Then Exit Sub
    ac = Trim$(Replace(Replace(ac, vbCr, " "), vbLf, " "))
    mTamErr = mTamAdim & ", " & ad & IIf(no <> 0, " " & no, "") & ": " & Left$(ac, 120)
End Sub

' Sayılacak ölçüt ya da okunacak koşul değeri sıraya girer
Private Sub TamEkle(ByVal c As Long, ByVal key As String, ByVal k1 As String, ByVal k2 As String, ByVal f As String, ByVal bek As Long)
    mTamQN = mTamQN + 1
    If mTamQN = 1 Then
        ReDim mTamQF(1 To 64)
        ReDim mTamQK(1 To 64)
        ReDim mTamQ1(1 To 64)
        ReDim mTamQ2(1 To 64)
        ReDim mTamQC(1 To 64)
        ReDim mTamQB(1 To 64)
    ElseIf mTamQN > UBound(mTamQF) Then
        ReDim Preserve mTamQF(1 To 2 * mTamQN)
        ReDim Preserve mTamQK(1 To 2 * mTamQN)
        ReDim Preserve mTamQ1(1 To 2 * mTamQN)
        ReDim Preserve mTamQ2(1 To 2 * mTamQN)
        ReDim Preserve mTamQC(1 To 2 * mTamQN)
        ReDim Preserve mTamQB(1 To 2 * mTamQN)
    End If
    mTamQF(mTamQN) = f
    mTamQK(mTamQN) = key
    mTamQ1(mTamQN) = k1
    mTamQ2(mTamQN) = k2
    mTamQC(mTamQN) = c
    mTamQB(mTamQN) = bek
End Sub

' Sıradakilerin hepsi geçici hücrelere formül olarak yazılır, hesaplanır, okunur, silinir. Application.CountIfs ve Worksheet.Evaluate kullanılmaz:
' ikisi de "0,5" ve "1.10" ölçütünü ABD ayracıyla okur, Türkçe Excel'de hücreyle aynı sonucu vermez (gerçek Excel, 2 Ocak 2027)
Private Sub TamSayTop(ByVal ws As Object)
    Dim rg As Object, f() As Variant, v As Variant, n As Long, i As Long, c As Long, w As Variant
    n = mTamQN
    mTamQN = 0
    If n = 0 Then Exit Sub
    On Error GoTo Son
    c = ws.UsedRange.Column + ws.UsedRange.Columns.Count + 1
    Set rg = ws.Range(ws.Cells(1, c), ws.Cells(n, c))
    ReDim f(1 To n, 1 To 1)
    For i = 1 To n
        f(i, 1) = "=" & mTamQF(i)
    Next i
    rg.NumberFormat = "General"
    rg.Formula = f
    rg.Calculate
    v = rg.Value
    rg.Clear
    For i = 1 To n
        If n = 1 Then w = v Else w = v(i, 1)
        If mTamQC(i) = 0 Then
            If Not IsError(w) Then
                If Not IsEmpty(w) Then
                    mTamEN = mTamEN + 1
                    ReDim Preserve mTamEV(1 To mTamEN)
                    mTamEV(mTamEN) = CDbl(w)
                    IndexPut mTamEM, mTamQK(i), mTamEN
                End If
            End If
        Else
            c = TamOku(mTamQC(i), mTamQ1(i), mTamQ2(i), w)
            IndexPut mTamC, mTamQK(i), IIf(c >= 0 And c <> mTamQB(i), 2, 1)
            If c < 0 And Len(mTamQ1(i)) < 250 Then
                mTamSus = True
                TamIz T2("etiket sayımı", "counting labels"), 0, mTamQ1(i)
            End If
        End If
    Next i
    Exit Sub
Son:
    mTamSus = True
    TamIz T2("etiket sayımı, hata", "counting labels, error"), Err.Number, Err.Description
    Resume Geri
Geri:
    On Error Resume Next
    If Not rg Is Nothing Then rg.Clear
End Sub

' Bir etiketin 1.3.6 ölçütüyle tutan hücre sayısı: hesaplanan hücre (v); hatalıysa -1. c, k1, k2 denemeler için
Private Function TamOku(ByVal c As Long, ByVal k1 As String, ByVal k2 As String, ByVal v As Variant) As Long
    TamOku = -1
    If IsError(v) Then Exit Function
    If IsNumeric(v) Then TamOku = CLng(v)
End Function

' Sütundaki etiketler: yazı, sayı ve mantıksal hücre sayıları, sayı değeri. Etiket kırılım listelerindeki gibi CStr'dir, büyük küçük harf ayrılmaz
Private Sub TamScan(ByVal c As Long)
    Dim xv As Variant, r As Long, k As Long, n As Long, s As String, m As Object, lb() As String, a() As Double, d As Double, lr() As Long, nx() As Long
    If Not mTamM(c) Is Nothing Then Exit Sub
    xv = SourceColumn(c)
    Set m = NewSet()
    ReDim lb(1 To 64)
    ReDim a(1 To 8, 1 To 64)
    ReDim lr(1 To UBound(xv, 1))
    ReDim nx(1 To UBound(xv, 1))
    For r = 1 To UBound(xv, 1)
        If IsError(xv(r, 1)) Then
            mTamE(c) = True
        ElseIf Not IsEmpty(xv(r, 1)) Then
            s = CStr(xv(r, 1))
            If Len(s) > 0 Then
                k = IndexGet(m, LCase$(s))
                If k = 0 Then
                    n = n + 1
                    If n > UBound(lb) Then
                        ReDim Preserve lb(1 To 2 * n)
                        ReDim Preserve a(1 To 8, 1 To 2 * n)
                    End If
                    k = n
                    lb(k) = s
                    IndexPut m, LCase$(s), k
                End If
                lr(r) = k
                nx(r) = a(8, k)
                a(8, k) = r
                Select Case VarType(xv(r, 1))
                    Case vbString: a(1, k) = a(1, k) + 1
                    Case vbBoolean
                        a(3, k) = a(3, k) + 1
                        a(4, k) = IIf(xv(r, 1), 1, 0)
                    Case Else
                        d = CDbl(xv(r, 1))
                        a(2, k) = a(2, k) + 1
                        If VarType(xv(r, 1)) = vbDate Then a(7, k) = 1
                        If a(2, k) = 1 Then
                            a(4, k) = d
                            a(6, k) = d
                        End If
                        If d < a(4, k) Then a(4, k) = d
                        If d > a(6, k) Then a(6, k) = d
                        ' Formüle yazılan sayı hücredekiyle birebir aynı değilse (1/3, saatli tarih) yakınlıkla aranır
                        If a(4, k) <> a(6, k) Or Val(Str$(d)) <> d Then a(5, k) = 1
                End Select
            End If
        End If
    Next r
    mTamA(c) = a
    mTamR(c) = lr
    mTamX(c) = nx
    mTamV(c) = xv
    Set mTamM(c) = m
End Sub

' Etiketin ölçütü başka hücreleri de tutuyor ya da kendi hücrelerini kaçırıyor mu. kip: 0 "="&etiket, 1 10E4 yolu (ExpCrit), 2 süzgeç hücresi (önek yok), 3 yazıya çevrilmiş süzgeç
Private Function TamBad(ByVal c As Long, ByVal cel As Object, ByVal kip As Long) As Boolean
    Dim k As Long, n As Long, t As Long, key As String, s As String, h As String, x As String
    TamScan c
    s = CStr(cel.Value)
    k = IndexGet(mTamM(c), LCase$(s))
    If k = 0 Then Exit Function
    key = kip & "|" & c & "|" & LCase$(s)
    t = IndexGet(mTamC, key)
    ' "q" & anahtar: sayılmak üzere sıraya girdi (IndexPut var olan anahtarı değiştirmez)
    If t = 0 And IndexGet(mTamC, "q" & key) = 0 Then
        IndexPut mTamC, "q" & key, 1
        x = SrcRef(c)
        h = "'" & Replace(cel.Worksheet.Name, "'", "''") & "'!" & cel.Address
        n = mTamA(c)(1, k) + mTamA(c)(2, k) + mTamA(c)(3, k)
        If kip = 1 Then
            If InStr(1, s, "e", vbTextCompare) > 0 Then
                TamEkle c, key, s & "*", String$(Len(s), "?"), "COUNTIFS(" & x & "," & h & "&""*""," & x & ",REPT(""?"",LEN(" & h & ")))", n
            Else
                TamEkle c, key, "=" & s, "<>*e*", "COUNTIFS(" & x & ",""=""&" & h & "," & x & ",""<>*e*"")", n
            End If
        ElseIf kip = 0 Then
            TamEkle c, key, "=" & s, "", "COUNTIFS(" & x & ",""=""&" & h & ")", n
        Else
            TamEkle c, key, s, "", "COUNTIFS(" & x & "," & h & ")", n
        End If
        If Not mTamTop Then
            TamSayTop cel.Worksheet
            t = IndexGet(mTamC, key)
        End If
    End If
    TamBad = (t = 2)
End Function

' Tam eşitlik çarpanı. Hata hücresi 1/(...) ile ISNUMBER içinde, MATCH içinde kalır, çarpımı bozmaz; yazı hücresi sayıya eşit çıkmaz, ikisi ayrı aranır
Private Function TamText(ByVal x As String, ByVal cel As String) As String
    TamText = "ISNUMBER(1/(" & x & "=" & cel & "&""""))"
End Function
Private Function TamNum(ByVal x As String, ByVal v As String) As String
    TamNum = "ISNUMBER(" & x & ")*ISNUMBER(MATCH(" & x & "," & v & ",0))"
End Function
' Süzgeç hücresinin sayı ya da mantıksal karşılığı (h); mantıksal hücre 1 sayılmasın diye iki tür ayrı
Private Function TamSuz(ByVal x As String, ByVal h As String) As String
    TamSuz = "(ISNUMBER(" & x & ")+ISLOGICAL(" & x & "))*ISNUMBER(MATCH(" & x & "," & h & ",0))+ISNUMBER(" & h & ")*ISNUMBER(" & x & ")*ISNUMBER(1/(ABS(" & x & "-" & h & ")<=ABS(" & h & ")*1E-15))"
End Function
' Sayı ya da tarih gibi düz yazılan etiketin değeri ("12", "0,5"); "012" ve "1E5" düz değildir
Private Function TamDuz(ByVal c As Long, ByVal s As String, ByRef d As Double) As Boolean
    Dim k As Long
    On Error GoTo Son
    If IsNumeric(s) Then
        d = CDbl(s)
        TamDuz = (CStr(d) = s)
    ElseIf IsDate(s) Then
        d = CDbl(CDate(s))
        TamDuz = (CStr(CDate(s)) = s)
    End If
    If TamDuz Then
        ' Aynı değer başka etiketin hücresiyse (45000 ile 15.03.2023) eklenmez
        For k = 1 To UBound(mTamA(c), 2)
            If mTamA(c)(2, k) > 0 Then
                If mTamA(c)(4, k) <= d And mTamA(c)(6, k) >= d Then TamDuz = False
            End If
        Next k
    End If
    Exit Function
Son:
    TamDuz = False
    Err.Clear
End Function
' Etiketin çarpanı, 1.3.6 ölçütünün anlamıyla: yazı hücresi ile aynı yazılan sayı hücresi birlikte. Kurulumda olmayan tür de aranır, kod sonradan o türle yazılabilir
Private Function TamEq(ByVal c As Long, ByVal x As String, ByVal cel As String, ByVal s As String) As String
    Dim k As Long, t As String, v As Double, d As Double
    k = IndexGet(mTamM(c), LCase$(s))
    If k = 0 Then
        TamEq = "(" & TamText(x, cel) & ")"
        Exit Function
    End If
    ' Tarih etiketinin hücresi sayıdır, yazıya çevrilince 46154 olur
    If mTamA(c)(1, k) > 0 Or mTamA(c)(7, k) = 0 Then t = TamText(x, cel)
    If mTamA(c)(5, k) = 1 Then
        v = Val(Str$((mTamA(c)(4, k) + mTamA(c)(6, k)) / 2))
        ' Yazılan sabit 15 haneye yuvarlanır: yakınlık, hücredeki değerlerin sabite uzaklığıdır; bir sonraki etikete değmez
        d = Abs(mTamA(c)(6, k) - v)
        If Abs(mTamA(c)(4, k) - v) > d Then d = Abs(mTamA(c)(4, k) - v)
        If v <> 0 Then d = d + 0.05 * 10 ^ (Int(Log(Abs(v)) / Log(10)) - 14)
        t = t & IIf(Len(t) > 0, "+", "") & "ISNUMBER(" & x & ")*ISNUMBER(1/(ABS(" & x & "-(" & Trim$(Str$(v)) & "))<=" & Trim$(Str$(d)) & "))"
    ElseIf mTamA(c)(2, k) > 0 Then
        t = t & IIf(Len(t) > 0, "+", "") & TamNum(x, "{" & Trim$(Str$(mTamA(c)(4, k))) & "}")
    ElseIf mTamA(c)(3, k) = 0 Then
        If TamDuz(c, s, v) Then t = t & "+" & TamNum(x, "{" & Trim$(Str$(v)) & "}")
    End If
    If mTamA(c)(3, k) > 0 Then t = t & IIf(Len(t) > 0, "+", "") & "ISLOGICAL(" & x & ")*ISNUMBER(MATCH(" & x & ",{" & IIf(mTamA(c)(4, k) = 1, "TRUE", "FALSE") & "},0))"
    TamEq = "(" & t & ")"
End Function

' Son çağrının koşulları (TamTop okur): tür 1 etiket (a: sırası), 2 alt ve 3 üst sınır, 4 son harfleri yazan etiket dışarıda, 5 bu sayı dışarıda
Private Sub TamKos(ByVal tur As Long, ByVal c As Long, ByVal a As Double)
    mTamKS = mTamKS + 1
    mTamK(1, mTamKS) = tur
    mTamK(2, mTamKS) = c
    mTamK(3, mTamKS) = a
End Sub

' Koşulları tutan satırların toplamı ve sayısı, hücre formülüne hiç bakmadan. bas: satırları gezilecek etiket koşulu; yc: toplanan sütun (0: yalnız sayı)
Private Sub TamTop(ByVal bas As Long, ByVal yc As Long, ByRef top As Double, ByRef n As Double, ByRef buy As Double)
    Dim r As Long, i As Long, c As Long, uy As Boolean, v As Variant, s As String
    top = 0
    n = 0
    buy = 0
    If mTamK(3, bas) = 0 Then Exit Sub
    r = mTamA(mTamK(2, bas))(8, mTamK(3, bas))
    Do While r > 0
        uy = True
        For i = 1 To mTamKS
            c = mTamK(2, i)
            Select Case mTamK(1, i)
                Case 1: uy = (mTamR(c)(r) = mTamK(3, i))
                Case 2, 3, 5
                    v = mTamV(c)(r, 1)
                    If VarType(v) = vbDate Then v = CDbl(v)
                    If Not IsNumV(v) Then
                        uy = (mTamK(1, i) = 5)
                    ElseIf mTamK(1, i) = 2 Then
                        uy = (v >= mTamK(3, i))
                    ElseIf mTamK(1, i) = 3 Then
                        uy = (v < mTamK(3, i))
                    Else
                        uy = (v <> mTamK(3, i))
                    End If
                Case 4
                    s = ""
                    If Not IsError(mTamV(c)(r, 1)) Then s = LCase$(CStr(mTamV(c)(r, 1)))
                    uy = (Right$(s, mTamK(3, i)) <> IIf(mTamK(3, i) = 6, "toplam", "total"))
            End Select
            If Not uy Then Exit For
        Next i
        If uy Then
            If yc = 0 Then
                n = n + 1
            Else
                v = mTamV(yc)(r, 1)
                If VarType(v) = vbDate Then v = CDbl(v)
                If IsNumV(v) Then
                    n = n + 1
                    top = top + v
                    buy = buy + Abs(v)
                End If
            End If
        End If
        r = mTamX(mTamK(2, bas))(r)
    Loop
End Sub

' Yeni çağrı hedef hücrede hesaplanır, VBA'nın toplamıyla karşılaştırılır
Private Function TamDogru(ByVal fn As String, ByVal s As String, ByVal bas As Long, ByVal yc As Long) As Boolean
    Dim v As Variant, top As Double, n As Double, buy As Double, i As Long
    For i = 1 To mTamKS
        If mTamK(1, i) = 9 Then Exit Function
    Next i
    On Error GoTo Son
    mTamYaz = "=" & s
    mTamHuc.Formula = mTamYaz
    v = mTamHuc.Value
    TamTop bas, yc, top, n, buy
    If fn = "COUNTIFS" Then
        top = n
    ElseIf fn = "AVERAGEIFS" Then
        If n = 0 Then
            TamDogru = IsError(v)
            Exit Function
        End If
        top = top / n
    End If
    If IsError(v) Then Exit Function
    If Not IsNumeric(v) Then Exit Function
    TamDogru = (Abs(v - top) <= 0.000000001 * (buy + 1))
    Exit Function
Son:
    ' Yazılamayan formül: hücrede ne kaldığı bilinmiyor, baştan yazılsın
    mTamYaz = ""
    TamIz T2("deneme hesabı, hata", "trial, error"), Err.Number, Err.Description
    Err.Clear
End Function

' Biten formülü hücreye yazar; yazılamazsa eskisi kalır
Private Sub TamYazF(ByVal cel As Object, ByVal yeni As String, ByVal eski As String)
    On Error GoTo Son
    If yeni <> mTamYaz Then cel.Formula = yeni
    Exit Sub
Son:
    TamIz T2("yazma, hata", "writing, error"), Err.Number, Err.Description
    Resume Geri
Geri:
    ' Buradaki hata Son'a dönmesin: eski formül de yazılamazsa sayfanın hepsi geri alınır (TamFix)
    On Error Resume Next
    Err.Clear
    mTamKal = mTamKal Or 4
    cel.Formula = eski
    If cel.Formula <> eski Then mTamBoz = True
    Err.Clear
End Sub

' Formüldeki aralık hangi sütun (0: değil)
Private Function TamCol(ByVal x As String) As Long
    Dim c As Long
    x = Replace(x, "'", "")
    For c = 1 To mPN
        If x = Replace(SrcRef(c), "'", "") Then TamCol = c
        ' Adlar özetten kalır; özetten sonra sütun eklenmiş kitapta sütundan az ad vardır
        If mOzNmN >= c Then
            If Len(mOzNames(c)) > 0 And x = mOzNames(c) Then TamCol = c
        End If
        If TamCol > 0 Then Exit Function
    Next c
End Function

' f içinde p'de (açılan ayraçtan sonra) başlayan bağımsız değişkenler: 1. eleman ilk değişken; son: kapanan ayracın yeri, bulunamazsa 0
Private Function TamArgs(ByVal f As String, ByVal p As Long, ByRef son As Long) As Variant
    Dim w As String, i As Long, d As Long, q As Boolean, sq As Boolean, bas As Long, ch As String
    son = 0
    bas = p
    For i = p To Len(f)
        ch = Mid$(f, i, 1)
        ' Sayfa adında virgül ya da ayraç olabilir: 'A, B'!$A$2
        If ch = "'" And Not q Then sq = Not sq
        If sq Then
        ElseIf ch = """" Then
            q = Not q
        ElseIf Not q Then
            If ch = "(" Or ch = "{" Then d = d + 1
            If (ch = ")" Or ch = "}") And d > 0 Then
                d = d - 1
            ElseIf (ch = "," Or ch = ")") And d = 0 Then
                w = w & Chr$(30) & Mid$(f, bas, i - bas)
                bas = i + 1
                If ch = ")" Then
                    son = i
                    Exit For
                End If
            End If
        End If
    Next i
    TamArgs = Split(w, Chr$(30))
End Function

' Denetim için koşulun değeri: etiketlerle birlikte hücrede hesaplanır, denetlenirken okunur; yoksa çağrı denetlenemez sayılır (bilinmeyen tür: 9)
Private Function TamAl(ByVal ws As Object, ByVal e As String, ByVal c As Long, ByRef v As Double) As Boolean
    Dim k As Long
    If mTamTop Then
        If IndexGet(mTamC, "#" & mTamTur & "|" & e) = 0 Then
            IndexPut mTamC, "#" & mTamTur & "|" & e, 1
            TamEkle 0, e, "", "", "0+(" & e & ")", 0
        End If
        Exit Function
    End If
    If mTamHuc Is Nothing Then Exit Function
    TamScan c
    k = IndexGet(mTamEM, e)
    If k > 0 Then
        v = mTamEV(k)
        TamAl = True
    Else
        TamKos 9, c, 0
    End If
End Function

' Tek bir SUMIFS, COUNTIFS ya da AVERAGEIFS çağrısının tam eşitlikli karşılığı; gerek yoksa ya da çevrilemiyorsa boş
Private Function TamCall(ByVal ws As Object, ByVal fn As String, ByVal a As Variant, ByVal org As String) As String
    Dim i As Long, k As Long, c As Long, x As String, q As String, cel As String, s As String, t As String, y As String, bad As Boolean, flag As String, kip As Long, p As Long, all As String, kal As Boolean, yc As Long, ilk As Long, v As Double
    mTamKS = 0
    i = IIf(fn = "COUNTIFS", 1, 2)
    If i = 2 Then
        y = a(1)
        c = TamCol(y)
        If c = 0 Then Exit Function
        TamScan c
        kal = mTamE(c)
        yc = c
    End If
    all = "=""" & OzAll() & """"
    For i = i To UBound(a) - 1 Step 2
        x = a(i)
        q = a(i + 1)
        c = TamCol(x)
        If c = 0 Then Exit Function
        s = ""
        If Left$(q, 4) = """=""&" Then
            cel = Mid$(q, 5)
            kip = 0
            If i + 3 <= UBound(a) Then
                If a(i + 2) = x And a(i + 3) = """<>*e*""" Then Exit Function
            End If
            s = CStr(ws.Range(cel).Value)
            k = TamBad(c, ws.Range(cel), 0)
            TamKos 1, c, IndexGet(mTamM(c), LCase$(s))
            If k <> 0 Then
                bad = True
                ilk = mTamKS
            End If
            t = t & "*" & TamEq(c, x, cel, s)
        ElseIf Left$(q, 23) = "IF(ISNUMBER(SEARCH(""e""," Then
            cel = Mid$(q, 24, InStr(24, q, ")") - 24)
            If InStr(q, "REPT(") = 0 Then
                s = CStr(ws.Range(cel).Value)
                k = TamBad(c, ws.Range(cel), 1)
                TamKos 1, c, IndexGet(mTamM(c), LCase$(s))
                If k <> 0 Then
                    bad = True
                    ilk = mTamKS
                End If
                t = t & "*" & TamEq(c, x, cel, s)
            End If
        ElseIf InStr(q, all & ",""<>""&CHAR(1),") > 0 And Left$(q, 3) = "IF(" Then
            cel = Mid$(q, 4, InStr(q, "=") - 4)
            k = 0
            For p = 1 To oNF
                If oFCell(p) = cel And oFDim(p) = c Then k = p
            Next p
            If k > 0 Then
                If InStr(q, "REPT(") = 0 Then
                    s = CStr(ws.Range(cel).Value)
                    If s <> OzAll() Then
                        TamScan c
                        TamKos 1, c, IndexGet(mTamM(c), LCase$(s))
                    End If
                    If mTamF(k) Then
                        If InStr(flag, "$" & ColLetters(43 + k) & "$3") = 0 Then flag = flag & IIf(Len(flag) > 0, "+", "") & "$" & ColLetters(43 + k) & "$3"
                        t = t & "*((" & cel & all & ")+" & TamText(x, cel) & "+" & TamSuz(x, "$" & ColLetters(46 + k) & "$3") & ">0)"
                    Else
                        ' Süzgeç sütununda karışma yok: seçilen etiket yine de tam eşitlikle aranır
                        t = t & "*((" & cel & all & ")+ISNUMBER(1/(" & x & "&""""=" & cel & "&""""))>0)"
                    End If
                End If
            Else
                ' Aykırı değer: $B$4 Hariç ise o sayı dışarıda
                p = InStrRev(q, "&")
                If TamAl(ws, cel & Mid$(q, InStr(q, "="), InStr(q, ",") - InStr(q, "=")), c, v) Then
                    If v = 0 Then TamKos 5, c, Val(Mid$(q, p + 1, Len(q) - p - 1))
                End If
                t = t & "*((" & cel & Mid$(q, InStr(q, "="), InStr(q, ",") - InStr(q, "=")) & ")+ISERROR(MATCH(" & x & ",{" & Mid$(q, p + 1, Len(q) - p - 1) & "},0))>0)"
            End If
        ElseIf Left$(q, 5) = """>=""&" Or Left$(q, 4) = """<""&" Then
            p = InStr(q, "&")
            If TamAl(ws, Mid$(q, p + 1), c, v) Then TamKos IIf(Left$(q, 2) = """>", 2, 3), c, v
            t = t & "*ISNUMBER(" & x & ")*ISNUMBER(1/(" & x & Mid$(q, 2, p - 3) & Mid$(q, p + 1) & "))"
        ElseIf q = """<>*toplam""" Or q = """<>*total""" Then
            TamScan c
            TamKos 4, c, Len(q) - 5
            t = t & "*ISERROR(SEARCH(""" & Mid$(q, 5, Len(q) - 5) & """&CHAR(1)," & x & "&CHAR(1)))"
        ElseIf InStr(q, "$B$4=") > 0 And Left$(q, 3) = "IF(" Then
            p = InStrRev(q, "&")
            If TamAl(ws, "$B$4=" & Mid$(q, InStr(q, "$B$4=") + 5, InStr(q, ",") - InStr(q, "$B$4=") - 5), c, v) Then
                If v = 0 Then TamKos 5, c, Val(Mid$(q, p + 1, Len(q) - p - 1))
            End If
            t = t & "*(($B$4=" & Mid$(q, InStr(q, "$B$4=") + 5, InStr(q, ",") - InStr(q, "$B$4=") - 5) & ")+ISERROR(MATCH(" & x & ",{" & Mid$(q, p + 1, Len(q) - p - 1) & "},0))>0)"
        Else
            kal = True
        End If
    Next i
    If Not bad And Len(flag) = 0 Then Exit Function
    If kal Then
        mTamKal = mTamKal Or 1
        Exit Function
    End If
    t = "1" & t
    If fn = "COUNTIFS" Then
        s = "SUMPRODUCT(" & t & ")"
    ElseIf fn = "SUMIFS" Then
        s = "SUMPRODUCT(" & t & "," & y & ")"
    Else
        s = "SUMPRODUCT(" & t & "," & y & ")/SUMPRODUCT(" & t & "*ISNUMBER(" & y & "))"
    End If
    If bad And Not mTamHuc Is Nothing Then
        If Not TamDogru(fn, s, ilk, yc) Then
            mTamKal = mTamKal Or 4
            Exit Function
        End If
    End If
    If bad Then mTamCan = mTamCan + 1 Else s = "IF(" & flag & "," & s & "," & org & ")"
    If Not mTamHuc Is Nothing Then mTamN = mTamN + 1
    TamCall = s
End Function

' Formülün içindeki çağrılar; değişen yoksa formül aynen döner
Private Function TamFormula(ByVal ws As Object, ByVal f As String) As String
    Dim i As Long, p As Long, son As Long, a As Variant, fn As Variant, org As String, y As String, ilk As Long, ad As String
    p = 1
    Do
        ilk = 0
        For Each fn In Array("SUMIFS", "COUNTIFS", "AVERAGEIFS")
            i = InStr(p, f, fn & "(")
            If i > 0 And (ilk = 0 Or i < ilk) Then
                ilk = i
                ad = fn
            End If
        Next fn
        If ilk = 0 Then Exit Do
        a = TamArgs(f, ilk + Len(ad) + 1, son)
        If son = 0 Then Exit Do
        org = Mid$(f, ilk, son - ilk + 1)
        y = TamCall(ws, ad, a, org)
        If Len(y) = 0 Then y = org
        f = Left$(f, ilk - 1) & y & Mid$(f, son + 1)
        p = ilk + Len(y)
    Loop
    TamFormula = f
End Function

' Yeni kurulmuş formüller (rng) bitince bir kez: yalnız karışan etiketlerin çağrıları değişir.
' Ölçüm (LibreOffice, 100.000 satır): SUMIFS 13 ms, SUMPRODUCT 20-100 ms. 200 çağrıyı aşan tabloda yavaşlayacağı, 2.000 çağrıyı aşanda ayrılmadığı söylenir
Private Sub TamFix(ByVal rng As Object)
    Dim f As Variant, r As Long, c As Long, q As Double
    On Error GoTo Son
    f = rng.Formula
    If Not IsArray(f) Then Exit Sub
    mTamKal = 0
    mTamBoz = False
    If Not mTamSus Then mTamErr = ""
    TamFixIc rng, f, q
    If mTamBoz Then GoTo Geri
    TamNot rng.Worksheet, q
    Exit Sub
Son:
    TamIz T2("hata", "error"), Err.Number, Err.Description
    Resume Geri
Geri:
    ' Ne olursa olsun sayfa 1.3.6'daki gibi kurulur: değişen formüller geri yazılır
    On Error Resume Next
    mTamBoz = True
    TamGeri rng, f
    mTamKal = 16
    TamNot rng.Worksheet, 0
End Sub
Private Sub TamGeri(ByVal rng As Object, ByVal f As Variant)
    Dim r As Long, c As Long, y As Variant
    On Error Resume Next
    Set mTamHuc = Nothing
    If Not IsArray(f) Then Exit Sub
    y = rng.Formula
    For r = 1 To UBound(f, 1)
        For c = 1 To UBound(f, 2)
            If Left$(CStr(f(r, c)), 1) = "=" Then
                If CStr(y(r, c)) <> CStr(f(r, c)) Then rng.Cells(r, c).Formula = CStr(f(r, c))
            End If
        Next c
    Next r
End Sub
Private Sub TamFixIc(ByVal rng As Object, ByRef f As Variant, ByRef q As Double)
    Dim r As Long, c As Long, n As Long, i As Long, s As String, y() As String, a() As Long
    Set mTamHuc = Nothing
    mTamCan = 0
    mTamQN = 0
    mTamAdim = T2("formül okuma", "reading formulas")
    ' Önce bütün etiketler ve koşullar toplanır, tek seferde sayılır
    Set mTamEM = NewSet()
    mTamEN = 0
    mTamTur = mTamTur + 1
    mTamTop = True
    For r = 1 To UBound(f, 1)
        For c = 1 To UBound(f, 2)
            If InStr(CStr(f(r, c)), "IFS(") > 0 Then s = TamFormula(rng.Worksheet, CStr(f(r, c)))
        Next c
    Next r
    mTamTop = False
    TamSayTop rng.Worksheet
    ' Ön geçiş bellekteki karışan etiketleri de saymıştı; eşikler yalnız asıl geçişi sayar
    mTamCan = 0
    ReDim y(1 To 64)
    ReDim a(1 To 2, 1 To 64)
    For r = 1 To UBound(f, 1)
        For c = 1 To UBound(f, 2)
            If InStr(CStr(f(r, c)), "IFS(") > 0 Then
                s = TamFormula(rng.Worksheet, CStr(f(r, c)))
                If s <> CStr(f(r, c)) Then
                    ' Excel'in formül sınırı 8192 karakter
                    If Len(s) < 8000 Then
                        n = n + 1
                        If n > UBound(y) Then
                            ReDim Preserve y(1 To 2 * n)
                            ReDim Preserve a(1 To 2, 1 To 2 * n)
                        End If
                        y(n) = s
                        a(1, n) = r
                        a(2, n) = c
                    Else
                        mTamKal = mTamKal Or 8
                    End If
                End If
            End If
        Next c
    Next r
    q = CDbl(mTamCan) * (mPLast - mPFirst + 1)
    If q > 200000000# Then
        mTamKal = mTamKal Or 2
    Else
        For i = 1 To n
            s = CStr(f(a(1, i), a(2, i)))
            Set mTamHuc = rng.Cells(a(1, i), a(2, i))
            mTamYaz = s
            mTamAdim = T2("formül denetimi ", "checking formula ") & mTamHuc.Address(False, False)
            s = TamFormula(rng.Worksheet, s)
            TamYazF mTamHuc, s, CStr(f(a(1, i), a(2, i)))
        Next i
        Set mTamHuc = Nothing
    End If
End Sub

' Ayrılamayan ya da yavaş sayfanın notu: özette B2'ye, ötekilerde iletiyle
Private Sub TamNot(ByVal ws As Object, ByVal q As Double)
    Dim s As String
    If mTamSus And mTamKal = 0 Then mTamKal = 16
    If mTamKal = 16 Then
        s = T2("Birbirine benzeyen kodların (012 ile 12, 1E5 ile 10E4 gibi) karışıp karışmadığı denetlenemedi; böyle kodlar varsa toplamları birlikte görünebilir.", "Whether codes that look alike (such as 012 and 12, 1E5 and 10E4) are mixed could not be checked; if there are any, their totals may appear together.")
    ElseIf mTamKal <> 0 Then
        s = T2("Birbirine benzeyen kodlar (012 ile 12, 1E5 ile 10E4 gibi) bu sayfada tam ayrılamadı, toplamları birlikte görünebilir: ", "Codes that look alike (such as 012 and 12, 1E5 and 10E4) could not be fully separated on this sheet, their totals may appear together: ")
        If (mTamKal And 2) > 0 Then
            s = s & T2("satır ve kod sayısı çok fazla.", "there are too many rows and codes.")
        ElseIf (mTamKal And 1) > 0 Then
            s = s & T2("toplanan sütunda hata hücresi var.", "the summed column contains error cells.")
        Else
            s = s & T2("ayrı toplama denetimden geçmedi, önceki formül bırakıldı.", "the separate total failed its check, so the earlier formula was kept.")
        End If
    ElseIf q > 20000000# Then
        s = T2("Birbirine benzeyen kodlar (012 ile 12 gibi) ayrı toplandı; satır çok olduğu için bu sayfanın hesabı birkaç saniye sürebilir.", "Codes that look alike (such as 012 and 12) were summed separately; with this many rows, this sheet may take a few seconds to calculate.")
    Else
        Exit Sub
    End If
    If mTamKal <> 0 And Len(mTamErr) > 0 Then s = s & " (" & mTamErr & ")"
    If ws.Name = OzTamAd() Then
        ' Not satırı (B2) bu adımdan önce yazıldı
        mOS.Range("B2").Value = "'" & mOS.Range("B2").Value & IIf(Right$(mOS.Range("B2").Value, 1) = ".", " ", ". ") & s
        mOS.Rows(2).RowHeight = 45
    ElseIf mTamSoz <> s Then
        mTamSoz = s
        Say s
    End If
End Sub
' Özetin karışan kod adımı. Hata çıkarsa süzgeç hücreleri ve formüller bu adımdan önceki hâline döner, özet kurulur, not düşer
Private Sub TamOzet()
    Dim rng As Object, f As Variant, k As Long, i As Long, n As Long, sf(1 To 3) As Variant, nf(1 To 3) As String, sl() As Variant, cel As Object
    On Error GoTo Son
    Erase mTamF
    mTamTop = False
    mTamQN = 0
    mTamBoz = False
    If Not mTamSus Then mTamErr = ""
    mTamAdim = T2("özet süzgeci", "summary filter")
    Set rng = mOS.UsedRange
    f = rng.Formula
    ReDim sl(1 To 3, 6 To 306)
    For k = 1 To oNF
        sf(k) = mOS.Range(oFCell(k)).Value
        nf(k) = mOS.Range(oFCell(k)).NumberFormat
        For i = 6 To 306
            sl(k, i) = mOS.Cells(i, 29 + k).Value
        Next i
    Next k
    TamFilters
    TamFix mOS.UsedRange
    If Not mTamBoz Then Exit Sub
    GoTo Geri
Son:
    TamIz T2("hata", "error"), Err.Number, Err.Description
    Resume Hata
Hata:
    On Error Resume Next
    mTamKal = 16
    TamNot mOS, 0
Geri:
    On Error Resume Next
    TamGeri rng, f
    For k = 1 To oNF
        If mTamF(k) Then
            mTamF(k) = False
            mOS.Range(oFCell(k)).NumberFormat = nf(k)
            For i = 5 To 306
                If i = 5 Then Set cel = mOS.Range(oFCell(k)) Else Set cel = mOS.Cells(i, 29 + k)
                If i = 5 Then
                    If VarType(sf(k)) = vbString Then cel.Value = "'" & sf(k) Else cel.Value = sf(k)
                ElseIf Not IsEmpty(sl(k, i)) Then
                    If VarType(sl(k, i)) = vbString Then cel.Value = "'" & sl(k, i) Else cel.Value = sl(k, i)
                End If
            Next i
            mOS.Range(mOS.Cells(3, 43 + k), mOS.Cells(306, 43 + k)).ClearContents
            mOS.Range(mOS.Cells(3, 46 + k), mOS.Cells(306, 46 + k)).ClearContents
        End If
    Next k
End Sub

' Kurulmakta olan özet sayfasının adı (yoksa boş)
Private Function OzTamAd() As String
    On Error Resume Next
    OzTamAd = mOS.Name
End Function

' Özet süzgeçleri: listesinde karışan etiket olan sütunun hücresi yazı olur; AR:AT karışan etiketin işareti, AU:AW sayı hücresinin değeri
Private Sub TamFilters()
    Dim k As Long, c As Long, i As Long, n As Long, lc As Long, j As Long, s As String, lst As String, e As String, rng As Object, f As Variant, r As Long, d As Double
    For k = 1 To oNF
        c = oFDim(k)
        lc = 29 + k
        mTamTop = True
        If mPKind(c) <> K_NUM And mPKind(c) <> K_DATE Then
            n = 6
            Do While Len(CStr(mOS.Cells(n, lc).Value)) > 0
                If TamBad(c, mOS.Cells(n, lc), IIf(mPExp(c), 1, 2)) Then n = n
                n = n + 1
            Loop
        End If
        mTamTop = False
    Next k
    TamSayTop mOS
    For k = 1 To oNF
        mTamF(k) = False
        c = oFDim(k)
        lc = 29 + k
        If mPKind(c) <> K_NUM And mPKind(c) <> K_DATE Then
            n = 5
            Do While Len(CStr(mOS.Cells(n + 1, lc).Value)) > 0
                n = n + 1
                If TamBad(c, mOS.Cells(n, lc), IIf(mPExp(c), 1, 2)) Then mTamF(k) = True
            Loop
            If mTamF(k) Then
                s = CStr(mOS.Range(oFCell(k)).Value)
                mOS.Range(oFCell(k)).NumberFormat = "@"
                mOS.Range(oFCell(k)).Value = "'" & s
                mTamTop = True
                For i = 6 To n
                    mOS.Cells(i, lc).Value = "'" & CStr(mOS.Cells(i, lc).Value)
                    If TamBad(c, mOS.Cells(i, lc), IIf(mPExp(c), 1, 3)) Then mTamF(k) = True
                Next i
                mTamTop = False
                TamSayTop mOS
                For i = 6 To n
                    s = CStr(mOS.Cells(i, lc).Value)
                    If TamBad(c, mOS.Cells(i, lc), IIf(mPExp(c), 1, 3)) Then mOS.Cells(i, 43 + k).Value = 1
                    j = IndexGet(mTamM(c), LCase$(s))
                    If j > 0 Then
                        If mTamA(c)(2, j) > 0 Then
                            mOS.Cells(i, 46 + k).Value = mTamA(c)(4, j)
                        ElseIf mTamA(c)(3, j) > 0 Then
                            ' Yazıya dönen DOĞRU/YANLIŞ eski ölçütle aranamaz
                            mOS.Cells(i, 43 + k).Value = 1
                            mOS.Cells(i, 46 + k).Value = (mTamA(c)(4, j) = 1)
                        ElseIf TamDuz(c, s, d) Then
                            mOS.Cells(i, 46 + k).Value = d
                        End If
                    End If
                Next i
                lst = "1/(" & OA(6, lc) & ":" & OA(n, lc) & "=" & oFCell(k) & ")"
                e = OA(6, 43 + k) & ":" & OA(n, 43 + k)
                mOS.Cells(3, 43 + k).Formula = "=IFERROR(LOOKUP(2," & lst & "/(" & e & "=1)," & e & "),0)"
                e = OA(6, 46 + k) & ":" & OA(n, 46 + k)
                mOS.Cells(3, 46 + k).Formula = "=IFERROR(LOOKUP(2," & lst & "/(" & e & "<>"""")," & e & "),CHAR(1))"
            End If
        End If
    Next k
    ' Stok özetinin SUMPRODUCT süzgeci: hücre artık yazı, sayı olarak duran kod değeriyle de aranır
    Set rng = mOS.UsedRange
    For k = 1 To oNF
        If mTamF(k) Then
            mOS.Range("AR:AW").EntireColumn.Hidden = True
            f = rng.Formula
            s = Replace(OzSrc(oFDim(k)), "'", "") & "=" & oFCell(k) & ")"
            For r = 1 To UBound(f, 1)
                For i = 1 To UBound(f, 2)
                    If InStr(CStr(f(r, i)), "SUMPRODUCT(") > 0 And InStr(Replace(CStr(f(r, i)), "'", ""), s) > 0 Then
                        rng.Cells(r, i).Formula = Replace(CStr(f(r, i)), "=" & oFCell(k) & ")", "=" & oFCell(k) & ")+(" & OzSrc(oFDim(k)) & "=" & OA(3, 46 + k) & ")")
                    End If
                Next i
            Next r
        End If
    Next k
End Sub

' Pano yardımcı tablosu: en son kurulan blok
Private Sub K2Tam(ByVal wsH As Object)
    Dim u As Object
    If mKN < 1 Then Exit Sub
    On Error Resume Next
    Set u = wsH.UsedRange
    TamFix wsH.Range(wsH.Cells(3, mKB), wsH.Cells(4 + mKN, u.Column + u.Columns.Count))
End Sub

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

' Kategorileri büyükten küçüğe verir. Büyük küçük harf ayrımı SUMIFS gibi yok sayılır.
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
    mKAll = n
    If n > limit Then n = limit
    ReDim names(1 To n)
    ReDim vals(1 To n)
    For i = 1 To n
        names(i) = nm(ord(i))
        vals(i) = v(ord(i))
    Next i
    TopCats = n
End Function

' Dönem başları: ay veya gün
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
        wsH.Cells(3 + n, mKB).Value = "Diğer"
        wsH.Cells(3 + n, mKB + 1).Formula = "=SUM(" & IIf(Len(sp.Y) = 0 Or sp.Agg = "count", "COUNTIFS(" & xr & ",""?*"")", YRefOf(sp.Y)) & ")-SUM(" & wsH.Range(wsH.Cells(4, mKB + 1), wsH.Cells(2 + n, mKB + 1)).Address & ")"
    End If
    ' "Diğer" satırı olmayan grafikte kesilen değerler söylenir
    If Not withOther And mKAll > n Then mKNote = T2("En büyük " & n & " değer gösteriliyor; " & (mKAll - n) & " değer daha var.", "Showing the " & n & " largest values; there are " & (mKAll - n) & " more.")
    mKN = n
End Sub

Private Sub K2TimeRows(ByVal wsH As Object, ByRef sp As GSpec)
    Dim p() As Double, g As String, i As Long, dr As String, yr As String, a As String
    g = PeriodStarts(sp.X, p)
    dr = SrcByName(sp.X)
    yr = YRefOf(sp.Y)
    For i = 1 To UBound(p)
        wsH.Cells(3 + i, mKB).Value = p(i)
        wsH.Cells(3 + i, mKB).NumberFormat = IIf(g = "month", OtoAyF("mmm yy"), OtoDF())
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

' Yardımcı tabloyu yazar: 3. satır başlık, sonraki satırlar veri, ilk sütun etiket
Public Sub K2Helper(ByVal wsH As Object, ByRef sp As GSpec)
    Dim i As Long, n As Long, xr As String, yr As String, y2r As String, a As String, names() As String, vals() As Double, g As String, p() As Double, ag2 As String
    mKB = NextPivotCol(wsH)
    mKN = 0
    mKC = 0
    If Len(sp.Y2) > 0 Then ag2 = IIf(mPSum(ProfileIndex(sp.Y2)), "sum", "mean")
    Select Case sp.K
        Case "lollipop", "funnel", "tBar"
            K2CatRows wsH, sp, 12, False
        Case "treemap"
            K2CatRows wsH, sp, 14, True
        Case "pareto"
            K2CatRows wsH, sp, 20, False
            K2Hdr wsH, Array(sp.X, ValueCaption(sp), "Kümülatif %")
            For i = 1 To mKN
                wsH.Cells(3 + i, mKB + 2).Formula = "=SUM(" & RangeA(wsH, 4, mKB + 1, 3 + i, mKB + 1) & ")/SUM(" & IIf(Len(sp.Y) = 0 Or sp.Agg = "count", "COUNTIFS(" & SrcByName(sp.X) & ",""?*"")", YRefOf(sp.Y)) & ")"
                wsH.Cells(3 + i, mKB + 2).NumberFormat = "0.0%"
            Next i
        Case "waterfall"
            K2CatRows wsH, sp, 10, True
            K2Hdr wsH, Array(sp.X, ValueCaption(sp), "Taban", "Artış", "Azalış", "Birikimli")
            n = mKN
            For i = 1 To n
                a = CellA(wsH, 3 + i, mKB + 1)
                wsH.Cells(3 + i, mKB + 5).Formula = "=SUM(" & RangeA(wsH, 4, mKB + 1, 3 + i, mKB + 1) & ")"
                If i = 1 Then
                    wsH.Cells(3 + i, mKB + 2).Value = 0
                Else
                    wsH.Cells(3 + i, mKB + 2).Formula = "=MIN(" & CellA(wsH, 2 + i, mKB + 5) & "," & CellA(wsH, 3 + i, mKB + 5) & ")"
                End If
                wsH.Cells(3 + i, mKB + 3).Formula = "=MAX(" & a & ",0)"
                wsH.Cells(3 + i, mKB + 4).Formula = "=MAX(-" & a & ",0)"
            Next i
            wsH.Cells(4 + n, mKB).Value = "Toplam"
            wsH.Cells(4 + n, mKB + 1).Formula = "=SUM(" & RangeA(wsH, 4, mKB + 1, 3 + n, mKB + 1) & ")"
            wsH.Cells(4 + n, mKB + 2).Value = 0
            wsH.Cells(4 + n, mKB + 3).Formula = "=" & CellA(wsH, 4 + n, mKB + 1)
            wsH.Cells(4 + n, mKB + 4).Value = 0
            wsH.Cells(4 + n, mKB + 5).Formula = "=" & CellA(wsH, 4 + n, mKB + 1)
            mKN = n + 1
        Case "cumul"
            K2Hdr wsH, Array("Dönem", ValueCaption(sp), "Kümülatif")
            K2TimeRows wsH, sp
            For i = 1 To mKN
                wsH.Cells(3 + i, mKB + 2).Formula = "=SUM(" & RangeA(wsH, 4, mKB + 1, 3 + i, mKB + 1) & ")"
            Next i
        Case "moving"
            K2Hdr wsH, Array("Dönem", ValueCaption(sp), "3 dönem ortalaması")
            K2TimeRows wsH, sp
            For i = 3 To mKN
                wsH.Cells(3 + i, mKB + 2).Formula = "=AVERAGE(" & RangeA(wsH, 1 + i, mKB + 1, 3 + i, mKB + 1) & ")"
            Next i
        Case "tLine"
            K2Hdr wsH, Array("Dönem", ValueCaption(sp))
            K2TimeRows wsH, sp
        Case "yoy"
            K2YoyRows wsH, sp
        Case "slope"
            K2SlopeRows wsH, sp
        Case "sunburst"
            K2SunRows wsH, sp
        Case "scatterL"
            K2ScatterRows wsH, sp
        Case "bubble", "bullet", "dumbbell", "variance"
            K2Hdr wsH, Array(sp.X, sp.Y, sp.Y2)
            n = TopCats(sp.X, sp.Y, sp.Agg, IIf(sp.K = "bubble", 25, IIf(sp.K = "variance", 15, 12)), names, vals)
            xr = SrcByName(sp.X)
            yr = SrcByName(sp.Y)
            y2r = SrcByName(sp.Y2)
            For i = 1 To n
                wsH.Cells(3 + i, mKB).Value = "'" & names(i)
                a = wsH.Cells(3 + i, mKB).Address
                wsH.Cells(3 + i, mKB + 1).Formula = "=" & ValF(yr, sp.Agg, CatCrit(xr, a))
                wsH.Cells(3 + i, mKB + 2).Formula = "=" & ValF(y2r, ag2, CatCrit(xr, a))
            Next i
            mKN = n
            If sp.K = "variance" Or sp.K = "bullet" Then
                K2Hdr wsH, Array(sp.X, sp.Y, sp.Y2, IIf(sp.K = "variance", "Fark", "Gerçekleşme"))
                For i = 1 To n
                    If sp.K = "variance" Then
                        wsH.Cells(3 + i, mKB + 3).Formula = "=" & CellA(wsH, 3 + i, mKB + 1) & "-" & CellA(wsH, 3 + i, mKB + 2)
                    Else
                        wsH.Cells(3 + i, mKB + 3).Formula = "=IFERROR(" & CellA(wsH, 3 + i, mKB + 1) & "/" & CellA(wsH, 3 + i, mKB + 2) & ",0)"
                        wsH.Cells(3 + i, mKB + 3).NumberFormat = "0.0%"
                    End If
                Next i
            ElseIf sp.K = "bubble" Then
                K2Hdr wsH, Array(sp.X, sp.Y, sp.Y2, "Kayıt")
                For i = 1 To n
                    wsH.Cells(3 + i, mKB + 3).Formula = "=COUNTIFS(" & CatCrit(xr, wsH.Cells(3 + i, mKB).Address) & ")"
                Next i
            End If
        Case "combo"
            K2Hdr wsH, Array("Dönem", sp.Y, sp.Y2)
            K2TimeRows wsH, sp
            g = PeriodStarts(sp.X, p)
            For i = 1 To mKN
                a = wsH.Cells(3 + i, mKB).Address
                wsH.Cells(3 + i, mKB + 2).Formula = "=" & ValF(SrcByName(sp.Y2), ag2, PerCrit(SrcByName(sp.X), a, NextEdge(a, g)))
            Next i
        Case "gauge"
            K2Hdr wsH, Array("Ölçü", "Değer")
            wsH.Cells(4, mKB).Value = "'" & sp.Y
            wsH.Cells(4, mKB + 1).Formula = "=" & TotF(sp.Y, sp.Agg)
            wsH.Cells(5, mKB).Value = "'" & sp.Y2
            wsH.Cells(5, mKB + 1).Formula = "=" & TotF(sp.Y2, ag2)
            wsH.Cells(6, mKB).Value = "Oran"
            wsH.Cells(6, mKB + 1).Formula = "=IFERROR(" & CellA(wsH, 4, mKB + 1) & "/" & CellA(wsH, 5, mKB + 1) & ",0)"
            wsH.Cells(7, mKB).Value = "Dolu"
            wsH.Cells(7, mKB + 1).Formula = "=MAX(0,MIN(" & CellA(wsH, 6, mKB + 1) & ",1.5))/1.5"
            wsH.Cells(8, mKB).Value = "Boş"
            wsH.Cells(8, mKB + 1).Formula = "=1-" & CellA(wsH, 7, mKB + 1)
            wsH.Cells(9, mKB).Value = "Alt"
            wsH.Cells(9, mKB + 1).Value = 1
            mKN = 6
        Case "box"
            K2BoxRows wsH, sp
    End Select
End Sub

Private Sub K2YoyRows(ByVal wsH As Object, ByRef sp As GSpec)
    Dim y0 As Long, y1 As Long, y As Long, m As Long, c As Long, dr As String, yr As String, f As String, cr As String, h As Long, a As Variant
    c = ProfileIndex(sp.X)
    y1 = Year(mPMax(c))
    y0 = Year(mPMin(c))
    If y1 - y0 > 4 Then y0 = y1 - 4
    dr = SrcByName(sp.X)
    yr = YRefOf(sp.Y)
    wsH.Cells(3, mKB).Value = "Ay"
    a = LxMonths()
    For m = 1 To 12
        wsH.Cells(3 + m, mKB).Value = a(m - 1)
    Next m
    h = 0
    For y = y0 To y1
        h = h + 1
        wsH.Cells(3, mKB + h).Value = "'" & y
        For m = 1 To 12
            cr = PerCrit(dr, "DATE(" & y & "," & m & ",1)", "DATE(" & y & "," & (m + 1) & ",1)")
            f = "=IF(COUNTIFS(" & cr & ")=0,NA()," & ValF(yr, sp.Agg, cr) & ")"
            wsH.Cells(3 + m, mKB + h).Formula = f
        Next m
    Next y
    mKC = h + 1
    mKN = 12
End Sub

Private Sub K2SlopeRows(ByVal wsH As Object, ByRef sp As GSpec)
    Dim y0 As Long, y1 As Long, c As Long, names() As String, vals() As Double, n As Long, i As Long, dr As String, xr As String, yr As String, a As String
    c = ProfileIndex(sp.X2)
    y0 = Year(mPMin(c))
    y1 = Year(mPMax(c))
    If y1 <= y0 Then
        mKNote = "Eğim grafiği için en az iki yıl gerekir."
        Exit Sub
    End If
    n = TopCats(sp.X, sp.Y, sp.Agg, 8, names, vals)
    dr = SrcByName(sp.X2)
    xr = SrcByName(sp.X)
    yr = YRefOf(sp.Y)
    K2Hdr wsH, Array(sp.X, CStr(y0), CStr(y1))
    For i = 1 To n
        wsH.Cells(3 + i, mKB).Value = "'" & names(i)
        a = wsH.Cells(3 + i, mKB).Address
        wsH.Cells(3 + i, mKB + 1).Formula = "=" & ValF(yr, sp.Agg, CatCrit(xr, a) & "," & PerCrit(dr, "DATE(" & y0 & ",1,1)", "DATE(" & (y0 + 1) & ",1,1)"))
        wsH.Cells(3 + i, mKB + 2).Formula = "=" & ValF(yr, sp.Agg, CatCrit(xr, a) & "," & PerCrit(dr, "DATE(" & y1 & ",1,1)", "DATE(" & (y1 + 1) & ",1,1)"))
    Next i
    mKN = n
End Sub

Private Sub K2SunRows(ByVal wsH As Object, ByRef sp As GSpec)
    Dim n1() As String, n2() As String, v() As Double, a As Long, b As Long, i As Long, j As Long, r As Long, xr As String, x2r As String, yr As String
    a = TopCats(sp.X, sp.Y, sp.Agg, 8, n1, v)
    b = TopCats(sp.X2, sp.Y, sp.Agg, 6, n2, v)
    xr = SrcByName(sp.X)
    x2r = SrcByName(sp.X2)
    yr = YRefOf(sp.Y)
    K2Hdr wsH, Array(sp.X, sp.X2, ValueCaption(sp))
    For i = 1 To a
        For j = 1 To b
            r = r + 1
            wsH.Cells(3 + r, mKB).Value = "'" & n1(i)
            wsH.Cells(3 + r, mKB + 1).Value = "'" & n2(j)
            wsH.Cells(3 + r, mKB + 2).Formula = "=" & ValF(yr, sp.Agg, CatCrit(xr, wsH.Cells(3 + r, mKB).Address) & "," & CatCrit(x2r, wsH.Cells(3 + r, mKB + 1).Address))
        Next j
    Next i
    mKN = r
End Sub

Private Sub K2ScatterRows(ByVal wsH As Object, ByRef sp As GSpec)
    Dim xv As Variant, yv As Variant, r As Long, n As Long, nR As Long, stepN As Long, i As Long, j As Long, tx As Double, ty As Double, ax() As Double, ay() As Double
    xv = SourceColumn(ProfileIndex(sp.X))
    yv = SourceColumn(ProfileIndex(sp.Y))
    nR = UBound(xv, 1)
    stepN = 1
    If nR > 800 Then stepN = nR \ 800 + 1
    ReDim ax(1 To nR \ stepN + 1)
    ReDim ay(1 To nR \ stepN + 1)
    For r = 1 To nR Step stepN
        If IsNumV(xv(r, 1)) And IsNumV(yv(r, 1)) Then
            n = n + 1
            ax(n) = xv(r, 1)
            ay(n) = yv(r, 1)
        End If
    Next r
    For i = 2 To n
        tx = ax(i)
        ty = ay(i)
        j = i - 1
        Do While j >= 1
            If ax(j) <= tx Then Exit Do
            ax(j + 1) = ax(j)
            ay(j + 1) = ay(j)
            j = j - 1
        Loop
        ax(j + 1) = tx
        ay(j + 1) = ty
    Next i
    K2Hdr wsH, Array(sp.X, sp.Y)
    For i = 1 To n
        wsH.Cells(3 + i, mKB).Value = ax(i)
        wsH.Cells(3 + i, mKB + 1).Value = ay(i)
    Next i
    mKN = n
End Sub

Public Function QuantileOf(ByRef v() As Double, ByVal n As Long, ByVal q As Double) As Double
    Dim f As Double, l As Long
    f = (n - 1) * q
    l = Int(f)
    If l >= n - 1 Then
        QuantileOf = v(n)
    Else
        QuantileOf = v(l + 1) + (v(l + 2) - v(l + 1)) * (f - l)
    End If
End Function

Private Sub K2BoxRows(ByVal wsH As Object, ByRef sp As GSpec)
    Dim names() As String, vals() As Double, n As Long, i As Long, r As Long, xv As Variant, yv As Variant, m As Long, v() As Double, j As Long, t As Double, k As Long
    n = TopCats(sp.X, sp.Y, "mean", 12, names, vals)
    xv = SourceColumn(ProfileIndex(sp.X))
    yv = SourceColumn(ProfileIndex(sp.Y))
    K2Hdr wsH, Array(sp.X, "En düşük", "1. çeyrek", "Medyan", "3. çeyrek", "En yüksek")
    ReDim v(1 To UBound(xv, 1))
    For i = 1 To n
        m = 0
        For r = 1 To UBound(xv, 1)
            If Not IsEmpty(xv(r, 1)) Then
                If LCase$(CStr(xv(r, 1))) = LCase$(names(i)) And IsNumV(yv(r, 1)) Then
                    m = m + 1
                    v(m) = yv(r, 1)
                End If
            End If
        Next r
        For j = 2 To m
            t = v(j)
            k = j - 1
            Do While k >= 1
                If v(k) <= t Then Exit Do
                v(k + 1) = v(k)
                k = k - 1
            Loop
            v(k + 1) = t
        Next j
        wsH.Cells(3 + i, mKB).Value = "'" & names(i)
        If m > 0 Then
            wsH.Cells(3 + i, mKB + 1).Value = v(1)
            wsH.Cells(3 + i, mKB + 2).Value = QuantileOf(v, m, 0.25)
            wsH.Cells(3 + i, mKB + 3).Value = QuantileOf(v, m, 0.5)
            wsH.Cells(3 + i, mKB + 4).Value = QuantileOf(v, m, 0.75)
            wsH.Cells(3 + i, mKB + 5).Value = v(m)
        End If
    Next i
    mKN = n
End Sub

' ---------- Çizim ----------

Private Function NewCh(ByVal ws As Object, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal ctype As Long, ByVal title As String, ByVal legend As Boolean) As Object
    Dim co As Object, ch As Object
    Set co = ws.ChartObjects.Add(x, y, w, h)
    Set ch = co.Chart
    ch.ChartType = ctype
    Do While ch.SeriesCollection.Count > 0
        ch.SeriesCollection(1).Delete
    Loop
    On Error Resume Next
    ch.PlotVisibleOnly = False
    ch.HasTitle = True
    ch.ChartTitle.Text = title
    ch.ChartTitle.Font.Size = 12
    ch.ChartTitle.Font.Bold = True
    ch.HasLegend = legend
    If legend Then ch.Legend.Position = -4160
    On Error GoTo 0
    Set NewCh = ch
End Function

Private Function AddSer(ByVal ch As Object, ByVal wsH As Object, ByVal col As Long) As Object
    Dim s As Object
    Set s = ch.SeriesCollection.NewSeries
    s.Name = "='" & wsH.Name & "'!" & wsH.Cells(3, mKB + col).Address
    s.XValues = wsH.Range(wsH.Cells(4, mKB), wsH.Cells(3 + mKN, mKB))
    s.Values = wsH.Range(wsH.Cells(4, mKB + col), wsH.Cells(3 + mKN, mKB + col))
    Set AddSer = s
End Function

Private Function K2Modern(ByVal ws As Object, ByVal ctype As Long, ByVal src As Object, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal title As String) As Boolean
    Dim sh As Object
    On Error GoTo Fail
    Set sh = ws.Shapes.AddChart2(-1, ctype, x, y, w, h)
    sh.Chart.SetSourceData src
    On Error Resume Next
    sh.Chart.PlotVisibleOnly = False
    sh.Chart.HasTitle = True
    sh.Chart.ChartTitle.Text = title
    On Error GoTo 0
    K2Modern = True
    Exit Function
Fail:
    Err.Clear
    On Error Resume Next
    If Not sh Is Nothing Then sh.Delete
    On Error GoTo 0
End Function

Private Sub FillSer(ByVal s As Object, ByVal c As Long)
    On Error Resume Next
    s.Format.Fill.ForeColor.RGB = c
    On Error GoTo 0
End Sub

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
    K2Tam wsH
    If mKN = 0 Then
        If Len(mKNote) = 0 Then mKNote = "Bu seçim için gösterilecek veri yok."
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
            If Application.WorksheetFunction.Min(wsH.Range(wsH.Cells(4, mKB + 5), wsH.Cells(3 + mKN, mKB + 5))) < 0 Then mKNote = "Birikimli değer sıfırın altına indiği için şelalenin bazı çubukları tam ölçekli görünmeyebilir. Tablo doğrudur."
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

Private Sub K2Draw2(ByVal ws As Object, ByVal wsH As Object, ByRef sp As GSpec, ByVal x As Double, ByVal y As Double, ByVal w As Double, ByVal h As Double, ByVal title As String, ByVal blue As Long, ByVal orange As Long)
    Dim ch As Object, s As Object, i As Long, mt As Long, src As Object, raw As Object
    Select Case sp.K
        Case "treemap", "funnel", "sunburst"
            mt = IIf(sp.K = "treemap", 117, IIf(sp.K = "sunburst", 120, 123))
            Set src = wsH.Range(wsH.Cells(3, mKB), wsH.Cells(3 + mKN, mKB + mKC - 1))
            If Not K2Modern(ws, mt, src, x, y, w, h, title) Then
                mKNote = "Bu Excel sürümünde " & K2Label(sp.K) & " grafiği yok (2016 ve sonrası gerekir). Yerine çubuk grafik eklendi."
                Set ch = NewCh(ws, x, y, w, h, 57, title, False)
                FillSer AddSer(ch, wsH, mKC - 1), blue
            End If
        Case "box"
            Set raw = Application.Union(mPWs.Range(mPWs.Cells(mPHdr, mPCol1 + ProfileIndex(sp.X) - 1), mPWs.Cells(mPLast, mPCol1 + ProfileIndex(sp.X) - 1)), mPWs.Range(mPWs.Cells(mPHdr, mPCol1 + ProfileIndex(sp.Y) - 1), mPWs.Cells(mPLast, mPCol1 + ProfileIndex(sp.Y) - 1)))
            If Not K2Modern(ws, 121, raw, x, y, w, h, title) Then
                mKNote = "Bu Excel sürümünde kutu grafiği yok (2016 ve sonrası gerekir). Yerine en düşük, medyan ve en yüksek çizildi."
                Set ch = NewCh(ws, x, y, w, h, 65, title, True)
                AddSer ch, wsH, 1
                AddSer ch, wsH, 3
                AddSer ch, wsH, 5
                On Error Resume Next
                ch.ChartGroups(1).HasHiLoLines = True
                For i = 1 To 3
                    LineOff ch.SeriesCollection(i)
                Next i
                On Error GoTo 0
            End If
        Case "scatterL"
            Set ch = NewCh(ws, x, y, w, h, 74, title, False)
            Set s = AddSer(ch, wsH, 1)
            On Error Resume Next
            ch.Axes(1).HasTitle = True
            ch.Axes(1).AxisTitle.Text = sp.X
            ch.Axes(2).HasTitle = True
            ch.Axes(2).AxisTitle.Text = sp.Y
            On Error GoTo 0
        Case "bubble"
            Set ch = NewCh(ws, x, y, w, h, 15, title, False)
            Set s = ch.SeriesCollection.NewSeries
            s.Name = sp.X
            s.XValues = wsH.Range(wsH.Cells(4, mKB + 1), wsH.Cells(3 + mKN, mKB + 1))
            s.Values = wsH.Range(wsH.Cells(4, mKB + 2), wsH.Cells(3 + mKN, mKB + 2))
            s.BubbleSizes = wsH.Range(wsH.Cells(4, mKB + 3), wsH.Cells(3 + mKN, mKB + 3))
            K2BubbleLabels s, wsH
            On Error Resume Next
            ch.Axes(1).HasTitle = True
            ch.Axes(1).AxisTitle.Text = sp.Y
            ch.Axes(2).HasTitle = True
            ch.Axes(2).AxisTitle.Text = sp.Y2
            On Error GoTo 0
        Case "combo"
            Set ch = NewCh(ws, x, y, w, h, 51, title, True)
            FillSer AddSer(ch, wsH, 1), blue
            Set s = AddSer(ch, wsH, 2)
            s.ChartType = 65
        Case "bullet"
            Set ch = NewCh(ws, x, y, w, h, 51, title, True)
            FillSer AddSer(ch, wsH, 1), blue
            Set s = AddSer(ch, wsH, 2)
            s.ChartType = 65
            On Error Resume Next
            LineOff s
            s.MarkerStyle = -4115
            s.MarkerSize = 14
            On Error GoTo 0
        Case "dumbbell"
            Set ch = NewCh(ws, x, y, w, h, 65, title, True)
            AddSer ch, wsH, 1
            AddSer ch, wsH, 2
            On Error Resume Next
            ch.ChartGroups(1).HasHiLoLines = True
            LineOff ch.SeriesCollection(1)
            LineOff ch.SeriesCollection(2)
            ch.SeriesCollection(1).MarkerSize = 9
            ch.SeriesCollection(2).MarkerSize = 9
            On Error GoTo 0
        Case "variance"
            Set ch = NewCh(ws, x, y, w, h, 51, title, False)
            Set s = AddSer(ch, wsH, 3)
            FillSer s, blue
            On Error Resume Next
            s.InvertIfNegative = True
            s.InvertColor = orange
            On Error GoTo 0
        Case "gauge"
            Set ch = NewCh(ws, x, y, w, h, -4120, title, False)
            Set s = ch.SeriesCollection.NewSeries
            s.XValues = wsH.Range(wsH.Cells(7, mKB), wsH.Cells(9, mKB))
            s.Values = wsH.Range(wsH.Cells(7, mKB + 1), wsH.Cells(9, mKB + 1))
            On Error Resume Next
            ch.ChartGroups(1).FirstSliceAngle = 270
            ch.ChartGroups(1).DoughnutHoleSize = 62
            FillSer s.Points(1), blue
            FillSer s.Points(2), RGB(225, 228, 232)
            FillOff s.Points(3)
            ch.ChartTitle.Text = title & ": " & PctText(wsH.Cells(6, mKB + 1).Value)
            On Error GoTo 0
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

Private Sub K2BubbleLabels(ByVal s As Object, ByVal wsH As Object)
    Dim i As Long
    On Error Resume Next
    For i = 1 To mKN
        s.Points(i).HasDataLabel = True
        s.Points(i).DataLabel.Text = wsH.Cells(3 + i, mKB).Text
        s.Points(i).DataLabel.Font.Size = 8
    Next i
    On Error GoTo 0
End Sub

' ---------- Takvim ve seyir tablosu ----------

Public Sub K2Calendar(ByRef sp As GSpec)
    Dim ws As Object, c As Long, last As Double, first As Double, start As Double, wk As Long, dw As Long, dr As String, yr As String, t As Double, a As String, cell As Object, cs As Object, nWeeks As Long, gn As Variant
    c = ProfileIndex(sp.X)
    last = Int(mPMax(c))
    first = Int(mPMin(c))
    If last - first > 370 Then first = last - 370
    start = first - (Weekday(first, vbMonday) - 1)
    dr = SrcByName(sp.X)
    yr = YRefOf(sp.Y)
    Set ws = NewReport("Takvim")
    ws.Range("A1").Value = "'" & K2SpecText(sp)
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    gn = Array("Pzt", "Sal", "Çar", "Per", "Cum", "Cmt", "Paz")
    For dw = 0 To 6
        ws.Cells(5 + dw, 1).Value = gn(dw)
    Next dw
    nWeeks = Int((last - start) / 7) + 1
    For wk = 0 To nWeeks - 1
        ws.Cells(3, 2 + wk).Value = start + wk * 7
        ws.Cells(3, 2 + wk).NumberFormat = "dd.mm"
        ws.Cells(3, 2 + wk).Orientation = 90
        ws.Cells(3, 2 + wk).Font.Size = 8
        For dw = 0 To 6
            t = start + wk * 7 + dw
            If t >= first And t <= last Then
                Set cell = ws.Cells(5 + dw, 2 + wk)
                a = ws.Cells(3, 2 + wk).Address(True, False) & "+" & dw
                cell.Formula = "=" & ValF(yr, sp.Agg, PerCrit(dr, a, a & "+1"))
                cell.NumberFormat = ";;;"
            End If
        Next dw
    Next wk
    On Error Resume Next
    ws.Range(ws.Cells(3, 2), ws.Cells(3, 1 + nWeeks)).ColumnWidth = 2.4
    Set cs = ws.Range(ws.Cells(5, 2), ws.Cells(11, 1 + nWeeks)).FormatConditions.AddColorScale(2)
    cs.ColorScaleCriteria(1).FormatColor.Color = RGB(235, 242, 251)
    cs.ColorScaleCriteria(2).FormatColor.Color = RGB(37, 106, 191)
    On Error GoTo 0
End Sub

Public Sub K2SparkTable(ByRef sp As GSpec)
    Dim ws As Object, names() As String, vals() As Double, n As Long, i As Long, p() As Double, g As String, j As Long, xr As String, dr As String, yr As String, a As String, h As String, c0 As Long
    n = TopCats(sp.X, sp.Y, sp.Agg, 20, names, vals)
    If n = 0 Then Exit Sub
    g = PeriodStarts(sp.X2, p)
    xr = SrcByName(sp.X)
    dr = SrcByName(sp.X2)
    yr = YRefOf(sp.Y)
    Set ws = NewReport("Seyir")
    ws.Range("A1").Value = "'" & K2SpecText(sp)
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 14
    HeaderAt ws, 3, Array(sp.X, ValueCaption(sp), "Seyir", "Son dönem")
    c0 = 6
    For j = 1 To UBound(p)
        ws.Cells(3, c0 + j - 1).Value = p(j)
        ws.Cells(3, c0 + j - 1).NumberFormat = IIf(g = "month", OtoAyF("mmm yy"), T2("dd.mm.yy", "[$-409]d mmm yy"))
    Next j
    For i = 1 To n
        ws.Cells(3 + i, 1).Value = "'" & names(i)
        a = ws.Cells(3 + i, 1).Address(False, True)
        ws.Cells(3 + i, 2).Formula = "=" & ValF(yr, sp.Agg, CatCrit(xr, a))
        For j = 1 To UBound(p)
            h = ws.Cells(3, c0 + j - 1).Address(True, False)
            ws.Cells(3 + i, c0 + j - 1).Formula = "=" & ValF(yr, sp.Agg, CatCrit(xr, a) & "," & PerCrit(dr, h, NextEdge(h, g)))
        Next j
        ws.Cells(3 + i, 4).Formula = "=" & ws.Cells(3 + i, c0 + UBound(p) - 1).Address(False, False)
    Next i
    TamFix ws.UsedRange
    On Error Resume Next
    ws.Range(ws.Cells(4, 3), ws.Cells(3 + n, 3)).SparklineGroups.Add 1, ws.Range(ws.Cells(4, c0), ws.Cells(3 + n, c0 + UBound(p) - 1)).Address(True, True, 1, True)
    ws.Columns(3).ColumnWidth = 24
    ws.Columns(1).ColumnWidth = 26
    ws.Columns(2).ColumnWidth = 16
    ws.Columns(4).ColumnWidth = 14
    On Error GoTo 0
End Sub

Private Sub HeaderAt(ByVal ws As Object, ByVal r As Long, ByVal items As Variant)
    Dim i As Long
    For i = 0 To UBound(items)
        ws.Cells(r, i + 1).Value = "'" & items(i)
        ws.Cells(r, i + 1).Font.Bold = True
    Next i
End Sub

' ---------- KPI kartları ----------

Private Function KpiNext(ByVal ws As Object) As Long
    Dim d As Long
    d = 4
    Do While Len(CStr(ws.Cells(2, d).Formula)) > 0
        d = d + 4
    Loop
    KpiNext = d
End Function

Private Sub KpiPut(ByVal ws As Object, ByVal d As Long, ByVal lbl As String, ByVal f As String, ByVal fmt As String)
    ws.Cells(2, d).Value = "'" & lbl
    ws.Cells(2, d).Font.Size = 10
    ws.Cells(3, d).Formula = f
    If Len(fmt) > 0 Then ws.Cells(3, d).NumberFormat = fmt
    ws.Cells(3, d).Font.Bold = True
    ws.Cells(3, d).Font.Size = 20
    ws.Cells(3, d).HorizontalAlignment = -4131
End Sub

Public Sub K2Kpi(ByVal ws As Object, ByVal wsH As Object, ByRef sp As GSpec)
    Dim d As Long, lbl As String, ag2 As String, i As Long, n As Long, p() As Double, gg As String, dc As Long, dr As String, yr As String, cr1 As String, cr0 As String, t1 As Double, t0 As Double, ve As String, s2 As GSpec, nmR As String, vR As String, pick As String
    d = KpiNext(ws)
    lbl = ValueCaption(sp)
    Select Case sp.K
        Case "kpiBig"
            KpiPut ws, d, lbl, "=" & TotF(sp.Y, sp.Agg), "#,##0"
        Case "kpiDelta", "kpiSpark"
            KpiPut ws, d, lbl, "=" & TotF(sp.Y, sp.Agg), "#,##0"
            dc = FirstDateCol()
            If dc = 0 Then
                mKNote = "Tarih sütunu olmadığı için kıyas yapılamadı."
                Exit Sub
            End If
            gg = PeriodStarts(mPNames(dc), p)
            dr = SrcRef(dc)
            yr = YRefOf(sp.Y)
            If sp.K = "kpiDelta" And UBound(p) >= 2 Then
                t1 = p(UBound(p))
                t0 = p(UBound(p) - 1)
                cr1 = PerCrit(dr, CStr(CLng(t1)), IIf(gg = "month", "EDATE(" & CLng(t1) & ",1)", CStr(CLng(t1) + 1)))
                cr0 = PerCrit(dr, CStr(CLng(t0)), CStr(CLng(t1)))
                ws.Cells(4, d).Formula = "=IFERROR(" & ValF(yr, sp.Agg, cr1) & "/" & ValF(yr, sp.Agg, cr0) & "-1,0)"
                ws.Cells(4, d).NumberFormat = "+0.0%"" son dönem"";-0.0%"" son dönem"";0.0%"" son dönem"""
            ElseIf sp.K = "kpiSpark" Then
                s2 = sp
                s2.X = mPNames(dc)
                s2.K = "tLine"
                K2Helper wsH, s2
                On Error Resume Next
                ws.Range(ws.Cells(4, d), ws.Cells(4, d + 2)).Merge
                ws.Cells(4, d).SparklineGroups.Add 1, wsH.Range(wsH.Cells(4, mKB + 1), wsH.Cells(3 + mKN, mKB + 1)).Address(True, True, 1, True)
                On Error GoTo 0
            End If
        Case "kpiTarget", "kpiProg"
            ag2 = IIf(mPSum(ProfileIndex(sp.Y2)), "sum", "mean")
            KpiPut ws, d, lbl, "=" & TotF(sp.Y, sp.Agg), "#,##0"
            ve = "IFERROR(" & TotF(sp.Y, sp.Agg) & "/" & TotF(sp.Y2, ag2) & ",0)"
            If sp.K = "kpiTarget" Then
                ws.Cells(4, d).Formula = "=" & ve
                ws.Cells(4, d).NumberFormat = "0.0%"" / " & Replace(sp.Y2, """", "") & """"
            Else
                ws.Cells(3, d).Formula = "=" & ve
                ws.Cells(3, d).NumberFormat = "0.0%"
                ws.Cells(4, d).Formula = "=REPT(""" & ChrW$(9608) & """,ROUND(MAX(0,MIN(" & ve & ",1))*20,0))&REPT(""" & ChrW$(9617) & """,20-ROUND(MAX(0,MIN(" & ve & ",1))*20,0))"
                ws.Cells(4, d).Font.Size = 8
            End If
        Case "kpiTop", "kpiLow"
            K2CatRows wsH, sp, 500, False
            If mKN = 0 Then Exit Sub
            nmR = "'" & wsH.Name & "'!" & wsH.Range(wsH.Cells(4, mKB), wsH.Cells(3 + mKN, mKB)).Address
            vR = "'" & wsH.Name & "'!" & wsH.Range(wsH.Cells(4, mKB + 1), wsH.Cells(3 + mKN, mKB + 1)).Address
            pick = IIf(sp.K = "kpiTop", "MAX", "MIN")
            KpiPut ws, d, IIf(sp.K = "kpiTop", "En yüksek ", "En düşük ") & sp.X, "=INDEX(" & nmR & ",MATCH(" & pick & "(" & vR & ")," & vR & ",0))", ""
            ws.Cells(4, d).Formula = "=" & pick & "(" & vR & ")"
            ws.Cells(4, d).NumberFormat = "#,##0"
        Case "kpiStrip"
            For i = 1 To mPN
                If mPKind(i) = K_NUM And mPUniq(i) > 1 And n < 5 Then
                    n = n + 1
                    KpiPut ws, d, IIf(mPSum(i), "Toplam ", "Ortalama ") & mPNames(i), "=" & TotF(mPNames(i), IIf(mPSum(i), "sum", "mean")), "#,##0"
                    d = d + 4
                End If
            Next i
            KpiPut ws, d, "Kayıt", "=ROWS(" & SrcRef(1) & ")", "#,##0"
    End Select
End Sub

' ---------- Dashboard şablonları ----------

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

Private Sub SablonAdd(ByRef sp As GSpec, ByVal kind As String, ByVal id As String, ByVal x As String, ByVal x2 As String, ByVal y As String, ByVal y2 As String, ByVal agg As String, ByVal grain As String)
    ResetSpec sp
    sp.Kind = kind
    sp.K = id
    sp.X = x
    sp.X2 = x2
    sp.Y = y
    sp.Y2 = y2
    sp.Agg = agg
    sp.Grain = grain
End Sub

Public Function SablonPlan(ByVal id As String) As String
    ' Şablondaki bileşenler sırayla
    Select Case id
        Case "pazarlama": SablonPlan = "words=gelir,donusum,tiklama,harcama,butce;dims=kanal,kampanya,kaynak;kpiStrip,trend,bar,pareto,regScatter"
        Case "musteri": SablonPlan = "words=ciro,tutar,siparis,puan;dims=musteri,segment,sehir;kpiStrip,pareto,treemap,bar,trend"
        Case "uretim": SablonPlan = "words=adet,miktar,fire,sure;dims=hat,makine,vardiya,urun;kpiStrip,control,bar,box,bottleneck"
        Case "proje": SablonPlan = "words=butce,maliyet,sure,ilerleme;dims=proje,gorev,durum,sorumlu;kpiStrip,gantt,spectrum,bar,trend"
        Case "satinalma": SablonPlan = "words=tutar,maliyet,fiyat,adet;dims=tedarikci,kategori,urun;kpiStrip,pareto,trend,bar,variance"
        Case "genel": SablonPlan = "words=;dims=;kpiStrip,trend,bar,share,heat"
        Case "yonetim": SablonPlan = "words=ciro,gelir,satis,tutar;dims=bolge,kategori;kpiStrip,trend,yoy,bar,pareto"
        Case "satis": SablonPlan = "words=ciro,satis,gelir,tutar;dims=urun,kategori,musteri,bolge;kpiStrip,trend,bar,bar2,pareto,map"
        Case "finans": SablonPlan = "words=gider,maliyet,opex,kar,tutar;dims=kalem,hesap,departman,birim;kpiStrip,trend,waterfall,variance,cumul"
        Case "operasyon": SablonPlan = "words=adet,miktar,sure,sevk;dims=depo,sube,magaza,hat;kpiStrip,trend,bar,box,heat"
        Case "ik": SablonPlan = "words=maas,ucret,yas,kidem;dims=departman,birim,unvan,cinsiyet;kpiStrip,bar,box,hist,share"
        Case "stok": SablonPlan = "words=stok,adet,miktar,deger;dims=urun,kategori,depo;kpiStrip,treemap,pareto,bar,trend"
        Case Else: SablonPlan = "words=ciro,satis,tutar;dims=bolge,sehir,il;kpiStrip,map,bar,stack,trend"
    End Select
End Function

Public Sub K2Sablon(ByVal id As String)
    Dim rl As Variant, plan As Variant, words As String, dims As String, kinds As Variant, i As Long, sp As GSpec, m As Long, m2 As Long, d As Long, d2 As Long, t As Long, yy As String, y2 As String, ag As String, x1 As String, x2 As String, tn As String, g As Long, done As Long, gr As String
    If Not ProfileActive() Then Exit Sub
    plan = Split(SablonPlan(id), ";")
    words = Mid$(plan(0), 7)
    dims = Mid$(plan(1), 6)
    kinds = Split(plan(2), ",")
    ' Önce değer, sonra başlık (Otorol)
    rl = Split(RpRoleOf(id), "|")
    m = RpPickM(words, CStr(rl(0)))
    m2 = RpGoal(m)
    If m2 = 0 Then m2 = WordCol(K_NUM, "", m)
    d = RpPickD(dims, CStr(rl(1)), 0)
    d2 = RpPickD("", "group", d)
    If d2 = 0 Then d2 = WordCol(K_CAT, "", d)
    t = FirstDateCol()
    If m > 0 Then yy = mPNames(m)
    If m2 > 0 Then y2 = mPNames(m2)
    If m > 0 Then ag = IIf(mPSum(m), "sum", "mean") Else ag = "count"
    If d > 0 Then x1 = mPNames(d)
    If d2 > 0 Then x2 = mPNames(d2)
    If t > 0 Then tn = mPNames(t)
    gr = "month"
    If t > 0 Then
        If mPMax(t) - mPMin(t) < 40 Then gr = "day"
    End If
    For i = 0 To UBound(kinds)
        ResetSpec sp
        Select Case kinds(i)
            Case "kpiStrip"
                SablonAdd sp, "k2", "kpiStrip", "", "", yy, "", ag, ""
            Case "trend"
                If t > 0 Then SablonAdd sp, "line", "", tn, "", yy, "", ag, gr
            Case "bar"
                If d > 0 Then SablonAdd sp, "bar", "", x1, "", yy, "", ag, ""
            Case "bar2"
                If d2 > 0 Then SablonAdd sp, "bar", "", x2, "", yy, "", ag, ""
            Case "share"
                If d > 0 And m > 0 Then
                    If mPMin(m) >= 0 And mPSum(m) Then SablonAdd sp, "share", "", x1, "", yy, "", "sum", ""
                End If
            Case "heat"
                If d > 0 And d2 > 0 Then SablonAdd sp, "heat", "", x1, x2, yy, "", ag, ""
            Case "stack"
                If d > 0 And d2 > 0 Then SablonAdd sp, "k2", "stackC", x1, x2, yy, "", ag, ""
            Case "pareto"
                If d > 0 And m > 0 Then SablonAdd sp, "k2", "pareto", x1, "", yy, "", "sum", ""
            Case "cumul"
                If t > 0 Then SablonAdd sp, "k2", "cumul", tn, "", yy, "", ag, ""
            Case "yoy"
                If t > 0 Then SablonAdd sp, "k2", "yoy", tn, "", yy, "", ag, ""
            Case "box"
                If d > 0 And m > 0 Then SablonAdd sp, "k2", "box", x1, "", yy, "", ag, ""
            Case "hist"
                If m > 0 Then SablonAdd sp, "hist", "", yy, "", "", "", "", ""
            Case "treemap"
                If d > 0 And m > 0 Then SablonAdd sp, "k2", "treemap", x1, "", yy, "", "sum", ""
            Case "waterfall"
                If d > 0 And m > 0 Then SablonAdd sp, "k2", "waterfall", x1, "", yy, "", "sum", ""
            Case "variance"
                If d > 0 And m > 0 And m2 > 0 Then SablonAdd sp, "k2", "variance", x1, "", yy, y2, ag, ""
            Case "regScatter"
                If m > 0 And m2 > 0 Then SablonAdd sp, "k2", "regScatter", mPNames(m), "", mPNames(m2), "", "", ""
            Case "control"
                If t > 0 Then SablonAdd sp, "k2", "control", tn, "", yy, "", ag, ""
            Case "bottleneck"
                If d > 0 And m > 0 Then SablonAdd sp, "k2", "bottleneck", x1, "", yy, "", ag, ""
            Case "spectrum"
                If d > 0 Then SablonAdd sp, "k2", "spectrum", mPNames(RpStatus(d)), "", "", "", "count", ""
            Case "gantt"
                If d > 0 And SecondDateCol() > 0 Then
                    SablonAdd sp, "k2", "gantt", x1, tn, "", "", "", ""
                    sp.X3 = mPNames(SecondDateCol())
                End If
            Case "map"
                g = GeoColumnFor(IIf(d > 0, d, 1))
                If g > 0 Then SablonAdd sp, "map", "", mPNames(g), "", yy, "", ag, ""
        End Select
        If Len(sp.Kind) > 0 Then
            done = done + 1
            If mNoDraw Then
                Print #1, "SABLON|" & id & "|" & sp.Kind & "|" & sp.K & "|" & sp.X & "|" & sp.X2 & "|" & sp.Y & "|" & sp.Y2 & "|" & sp.Agg
            Else
                PlaceSpec sp
                If Not ProfileActive() Then Exit Sub
            End If
        End If
    Next i
    If done = 0 Then Say "Bu şablon için uygun sütun bulunamadı."
    K2FlushNote
End Sub

' ---------- Raporlar ----------

Private Sub RepTitle(ByVal ws As Object, ByRef r As Long, ByVal txt As String)
    ws.Cells(r, 1).Value = "'" & txt
    ws.Cells(r, 1).Font.Bold = True
    ws.Cells(r, 1).Font.Size = 12
    r = r + 1
End Sub

Private Sub RepChart(ByVal ws As Object, ByVal wsH As Object, ByRef r As Long, ByVal kind As String, ByVal x As String, ByVal x2 As String, ByVal y As String, ByVal y2 As String, ByVal ag As String)
    Dim sp As GSpec
    SablonAdd sp, "k2", kind, x, x2, y, y2, ag, ""
    K2Place ws, wsH, sp, ws.Cells(r, 1).Left + 4, ws.Cells(r, 1).Top + 2, 620, 250
    r = r + 19
End Sub

Public Sub K2Rapor(ByVal id As String, ByVal label As String)
    Dim ws As Object, wsH As Object, wb As Object, r As Long, m As Long, m2 As Long, d As Long, t As Long, yy As String, ag As String, i As Long, n As Long, names() As String, vals() As Double, x1 As String, xr As String, c As Long, a As String, h As Long
    If Not ProfileActive() Then Exit Sub
    On Error GoTo Fail
    Set wb = mPWs.Parent
    m = WordCol(K_NUM, "", 0)
    d = WordCol(K_CAT, "", 0)
    t = FirstDateCol()
    If m > 0 Then yy = mPNames(m)
    If m > 0 Then ag = IIf(mPSum(m), "sum", "mean") Else ag = "count"
    If d > 0 Then
        x1 = mPNames(d)
        xr = SrcRef(d)
    End If
    Application.ScreenUpdating = False
    Set wsH = CalcSheet(wb)
    Set ws = NewReport("Rapor " & label)
    ws.Range("A1").Value = "'" & label
    ws.Range("A1").Font.Bold = True
    ws.Range("A1").Font.Size = 18
    ws.Range("A2").Value = "'" & mPWs.Name & ". " & OtoBugun()
    r = 4
    Select Case id
        Case "yonetim"
            RepTitle ws, r, "Özet"
            ws.Cells(r, 1).Value = "Kayıt"
            ws.Cells(r, 2).Formula = "=ROWS(" & SrcRef(1) & ")"
            r = r + 1
            If m > 0 Then
                ws.Cells(r, 1).Value = "'" & AggName(ag) & " " & yy
                ws.Cells(r, 2).Formula = "=" & TotF(yy, ag)
                ws.Cells(r, 2).NumberFormat = "#,##0.##"
                r = r + 2
            End If
            If t > 0 Then
                RepTitle ws, r, "Gelişim"
                RepChart ws, wsH, r, "tLine", mPNames(t), "", yy, "", ag
            End If
            If d > 0 Then
                RepTitle ws, r, x1 & " kırılımı"
                RepChart ws, wsH, r, "tBar", x1, "", yy, "", ag
            End If
            If d > 0 And m > 0 Then
                RepTitle ws, r, "Yoğunlaşma"
                RepChart ws, wsH, r, "pareto", x1, "", yy, "", "sum"
            End If
        Case "aylik"
            If t = 0 Then
                ws.Cells(r, 1).Value = "Bu rapor için tarih sütunu gerekir."
            Else
                RepTitle ws, r, "Aylık seyir"
                RepChart ws, wsH, r, "tLine", mPNames(t), "", yy, "", ag
                RepTitle ws, r, "Yıllara göre aylar"
                RepChart ws, wsH, r, "yoy", mPNames(t), "", yy, "", ag
                RepTitle ws, r, "Aylık tablo"
                RepAylik ws, r, t, yy, ag
            End If
        Case "donem"
            If t = 0 Then
                ws.Cells(r, 1).Value = "Bu rapor için tarih sütunu gerekir."
            ElseIf RepDonem(ws, r, t) Then
                RepTitle ws, r, "Aylık kıyas"
                RepChart ws, wsH, r, "yoy", mPNames(t), "", yy, "", ag
            End If
        Case "enler"
            If d = 0 Then
                ws.Cells(r, 1).Value = "Bu rapor için kategori sütunu gerekir."
            Else
                n = TopCats(x1, yy, ag, 100000, names, vals)
                RepTitle ws, r, "En yüksek 10"
                RepRows ws, r, names, 1, IIf(n < 10, n, 10), 1, x1, xr, yy, ag
                r = r + 1
                RepTitle ws, r, "En düşük 10"
                RepRows ws, r, names, n, IIf(n > 10, n - 9, 1), -1, x1, xr, yy, ag
                r = r + 1
                RepTitle ws, r, "Sıralama"
                RepChart ws, wsH, r, "tBar", x1, "", yy, "", ag
            End If
        Case "kirilim"
            n = 0
            For c = 1 To mPN
                If mPKind(c) = K_CAT And mPUniq(c) > 1 And mPUniq(c) <= 200 And n < 4 Then
                    n = n + 1
                    RepTitle ws, r, mPNames(c) & " kırılımı"
                    RepChart ws, wsH, r, "tBar", mPNames(c), "", yy, "", ag
                End If
            Next c
            If n = 0 Then ws.Cells(r, 1).Value = "Bu rapor için kategori sütunu gerekir."
        Case "ozet"
            If d = 0 Then
                ws.Cells(r, 1).Value = "Bu rapor için kategori sütunu gerekir."
            Else
                n = TopCats(x1, "", "count", 200, names, vals)
                ws.Cells(r, 1).Value = "'" & x1
                ws.Cells(r, 2).Value = "Kayıt"
                h = 2
                For c = 1 To mPN
                    If mPKind(c) = K_NUM And h < 7 Then
                        h = h + 1
                        ws.Cells(r, h).Value = "'" & IIf(mPSum(c), "Toplam ", "Ortalama ") & mPNames(c)
                    End If
                Next c
                ws.Range(ws.Cells(r, 1), ws.Cells(r, h)).Font.Bold = True
                For i = 1 To n
                    ws.Cells(r + i, 1).Value = "'" & names(i)
                    a = ws.Cells(r + i, 1).Address(False, True)
                    ws.Cells(r + i, 2).Formula = "=" & ValF("", "count", CatCrit(xr, a))
                    h = 2
                    For c = 1 To mPN
                        If mPKind(c) = K_NUM And h < 7 Then
                            h = h + 1
                            ws.Cells(r + i, h).Formula = "=" & ValF(SrcRef(c), IIf(mPSum(c), "sum", "mean"), CatCrit(xr, a))
                            ws.Cells(r + i, h).NumberFormat = "#,##0.##"
                        End If
                    Next c
                Next i
            End If
        Case "hedef"
            ' Plan değerden bulunur; adı Hedef/Bütçe ise gevşek değer kontrolü yeter (Otorol)
            m = RpPickM("", "money")
            m2 = RpGoal(m)
            If m2 = 0 Or m = 0 Then
                ws.Cells(r, 1).Value = "Bu rapor için ana ölçüyle birlikte ilerleyen bir plan, hedef ya da bütçe sütunu gerekir. Program bunu değerlerden arar; sütunun adı Hedef ya da Bütçe ise daha gevşek bir kontrolle de kabul eder."
            Else
                ws.Cells(r, 1).Value = "'" & mPNames(m)
                ws.Cells(r, 2).Formula = "=" & TotF(mPNames(m), "sum")
                ws.Cells(r + 1, 1).Value = "'" & mPNames(m2)
                ws.Cells(r + 1, 2).Formula = "=" & TotF(mPNames(m2), "sum")
                ws.Cells(r + 2, 1).Value = "Gerçekleşme"
                ws.Cells(r + 2, 2).Formula = "=IFERROR(B" & r & "/B" & (r + 1) & ",0)"
                ws.Cells(r + 2, 2).NumberFormat = "0.0%"
                r = r + 4
                If d > 0 Then
                    RepTitle ws, r, x1 & " bazında hedef"
                    RepChart ws, wsH, r, "bullet", x1, "", mPNames(m), mPNames(m2), "sum"
                    RepTitle ws, r, "Fark"
                    RepChart ws, wsH, r, "variance", x1, "", mPNames(m), mPNames(m2), "sum"
                End If
            End If
        Case "satis", "finans", "ik", "stok", "projerap", "genelrap"
            RepTopic ws, wsH, r, id
        Case Else
            HeaderAt ws, r, Array("Sütun", "Tür", "Boş", "Boş %", "Farklı değer")
            For c = 1 To mPN
                ws.Cells(r + c, 1).Value = "'" & mPNames(c)
                ws.Cells(r + c, 2).Value = IIf(mPKind(c) = K_NUM, "Sayı", IIf(mPKind(c) = K_DATE, "Tarih", "Kategori"))
                ws.Cells(r + c, 3).Formula = "=COUNTBLANK(" & SrcRef(c) & ")"
                ws.Cells(r + c, 4).Formula = "=C" & (r + c) & "/ROWS(" & SrcRef(c) & ")"
                ws.Cells(r + c, 4).NumberFormat = "0.0%"
                ws.Cells(r + c, 5).Value = mPUniq(c)
            Next c
    End Select
    On Error Resume Next
    TamFix ws.UsedRange
    ws.Columns(1).ColumnWidth = 30
    ws.Range("B:H").ColumnWidth = 15
    ws.Activate
    Application.ActiveWindow.DisplayGridlines = False
    ws.PageSetup.Zoom = False
    ws.PageSetup.FitToPagesWide = 1
    ws.PageSetup.FitToPagesTall = False
    On Error GoTo 0
    Application.ScreenUpdating = True
    If Not mNoDraw Then K2FlushNote
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub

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

Private Sub RepRows(ByVal ws As Object, ByRef r As Long, ByRef names() As String, ByVal i0 As Long, ByVal i1 As Long, ByVal stepI As Long, ByVal x1 As String, ByVal xr As String, ByVal yy As String, ByVal ag As String)
    Dim i As Long
    HeaderAt ws, r, Array(x1, "Değer")
    r = r + 1
    If i0 < 1 Or i1 < 1 Then Exit Sub
    For i = i0 To i1 Step stepI
        ws.Cells(r, 1).Value = "'" & names(i)
        ws.Cells(r, 2).Formula = "=" & ValF(YRefOf(yy), ag, CatCrit(xr, ws.Cells(r, 1).Address(False, True)))
        ws.Cells(r, 2).NumberFormat = "#,##0.##"
        r = r + 1
    Next i
End Sub

Private Sub RepAylik(ByVal ws As Object, ByRef r As Long, ByVal t As Long, ByVal yy As String, ByVal ag As String)
    Dim p() As Double, g As String, i As Long, a As String
    g = PeriodStarts(mPNames(t), p)
    HeaderAt ws, r, Array("Dönem", "Değer", "Önceki döneme göre")
    r = r + 1
    For i = 1 To UBound(p)
        ws.Cells(r, 1).Value = p(i)
        ws.Cells(r, 1).NumberFormat = IIf(g = "month", OtoAyF("mmm yyyy"), OtoDF())
        a = ws.Cells(r, 1).Address(False, True)
        ws.Cells(r, 2).Formula = "=" & ValF(YRefOf(yy), ag, PerCrit(SrcRef(t), a, NextEdge(a, g)))
        ws.Cells(r, 2).NumberFormat = "#,##0.##"
        If i > 1 Then
            ws.Cells(r, 3).Formula = "=IFERROR(B" & r & "/B" & (r - 1) & "-1,"""")"
            ws.Cells(r, 3).NumberFormat = "+0.0%;-0.0%;0.0%"
        End If
        r = r + 1
    Next i
End Sub

Private Function RepDonem(ByVal ws As Object, ByRef r As Long, ByVal t As Long) As Boolean
    Dim y1 As Long, y0 As Long, c As Long, dr As String, cr0 As String, cr1 As String, ag As String
    y1 = Year(mPMax(t))
    y0 = y1 - 1
    If Year(mPMin(t)) > y0 Then
        ws.Cells(r, 1).Value = "Karşılaştırma için en az iki yıl gerekir."
        r = r + 1
        Exit Function
    End If
    dr = SrcRef(t)
    cr0 = PerCrit(dr, "DATE(" & y0 & ",1,1)", "DATE(" & y1 & ",1,1)")
    cr1 = PerCrit(dr, "DATE(" & y1 & ",1,1)", "DATE(" & (y1 + 1) & ",1,1)")
    HeaderAt ws, r, Array("Ölçü", CStr(y0), CStr(y1), "Değişim")
    r = r + 1
    For c = 1 To mPN
        If mPKind(c) = K_NUM Then
            ag = IIf(mPSum(c), "sum", "mean")
            ws.Cells(r, 1).Value = "'" & AggName(ag) & " " & mPNames(c)
            ws.Cells(r, 2).Formula = "=" & ValF(SrcRef(c), ag, cr0)
            ws.Cells(r, 3).Formula = "=" & ValF(SrcRef(c), ag, cr1)
            ws.Cells(r, 4).Formula = "=IFERROR(C" & r & "/B" & r & "-1,"""")"
            ws.Cells(r, 2).NumberFormat = "#,##0.##"
            ws.Cells(r, 3).NumberFormat = "#,##0.##"
            ws.Cells(r, 4).NumberFormat = "+0.0%;-0.0%;0.0%"
            r = r + 1
        End If
    Next c
    r = r + 1
    RepDonem = True
End Function

' ---------- Formül denetimi: ek araçlar ----------

Public Function HardNumbers(ByVal f As String) As Long
    ' Formülde sabit yazılmış sayılar. 0 ve 1 sayılmaz, hücre başvurusu sayılmaz.
    Dim i As Long, n As Long, ch As String, prev As String, j As Long, tok As String, nx As String
    n = Len(f)
    i = 1
    Do While i <= n
        ch = Mid$(f, i, 1)
        If ch = """" Then
            i = i + 1
            Do While i <= n
                If Mid$(f, i, 1) = """" Then
                    If Mid$(f, i + 1, 1) = """" Then
                        i = i + 1
                    Else
                        Exit Do
                    End If
                End If
                i = i + 1
            Loop
        ElseIf ch = "'" Then
            i = i + 1
            Do While i <= n
                If Mid$(f, i, 1) = "'" Then Exit Do
                i = i + 1
            Loop
        ElseIf InStr("0123456789", ch) > 0 Then
            prev = " "
            If i > 1 Then prev = Mid$(f, i - 1, 1)
            j = i
            Do While j < n
                If InStr("0123456789.", Mid$(f, j + 1, 1)) = 0 Then Exit Do
                j = j + 1
            Loop
            tok = Mid$(f, i, j - i + 1)
            nx = " "
            If j < n Then nx = Mid$(f, j + 1, 1)
            If InStr("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz_$.:!", prev) = 0 And InStr("ABCDEFGHIJKLMNOPQRSTUVWXYZabcdefghijklmnopqrstuvwxyz_(:!", nx) = 0 Then
                If tok <> "0" And tok <> "1" Then HardNumbers = HardNumbers + 1
            End If
            i = j
        End If
        i = i + 1
    Loop
End Function

Public Function VolatileIn(ByVal f As String) As String
    Dim u As String, a As Variant, i As Long
    u = UCase$(f)
    a = Array("NOW(", "TODAY(", "RAND(", "RANDBETWEEN(", "OFFSET(", "INDIRECT(", "INFO(", "CELL(")
    For i = 0 To UBound(a)
        If InStr(u, CStr(a(i))) > 0 Then VolatileIn = VolatileIn & Left$(a(i), Len(a(i)) - 1) & " "
    Next i
    VolatileIn = Trim$(VolatileIn)
End Function

Private Function FormulaCells(ByVal ws As Object) As Object
    On Error Resume Next
    Set FormulaCells = ws.UsedRange.SpecialCells(-4123)
    If Err.Number <> 0 Then Set FormulaCells = Nothing
    Err.Clear
    On Error GoTo 0
End Function

' Sayfa sayfa formül taraması; satırları rapora yazar
Private Function ScanFormulas(ByVal kind As String) As Long
    Dim wb As Object, ws As Object, rep As Object, r As Long, c As Object, fc As Object, f As String, v As String, k As Long, repName As String
    Set wb = Application.ActiveWorkbook
    Select Case kind
        Case "hard": repName = "Sabit sayılı formül"
        Case "vol": repName = "Yenilenen formül"
        Case Else: repName = "En uzun formül"
    End Select
    Application.ScreenUpdating = False
    Set rep = NewReport(repName)
    HeaderAt rep, 1, Array("Sayfa", "Hücre", IIf(kind = "long", "Uzunluk", IIf(kind = "hard", "Sabit sayı adedi", "İşlev")), "Formül")
    r = 1
    For Each ws In wb.Worksheets
        If ws.Name <> rep.Name Then
            Set fc = FormulaCells(ws)
            If Not fc Is Nothing Then
                For Each c In fc.Cells
                    f = c.Formula
                    If kind = "hard" Then
                        k = HardNumbers(f)
                        v = CStr(k)
                    ElseIf kind = "vol" Then
                        v = VolatileIn(f)
                        k = Len(v)
                    Else
                        k = Len(f)
                        v = CStr(k)
                    End If
                    If k > 0 And r < 20000 Then
                        r = r + 1
                        rep.Cells(r, 1).Value = "'" & ws.Name
                        rep.Cells(r, 2).Value = "'" & c.Address(False, False)
                        If kind = "vol" Then
                            rep.Cells(r, 3).Value = "'" & v
                        Else
                            rep.Cells(r, 3).Value = CLng(v)
                        End If
                        rep.Cells(r, 4).Value = "'" & Left$(f, 500)
                    End If
                Next c
            End If
        End If
    Next ws
    If kind = "long" And r > 2 Then
        rep.Range(rep.Cells(1, 1), rep.Cells(r, 4)).Sort Key1:=rep.Cells(1, 3), Order1:=2, Header:=1
        If r > 51 Then rep.Range(rep.Rows(52), rep.Rows(r)).Delete
    End If
    On Error Resume Next
    rep.Range("A:C").EntireColumn.AutoFit
    rep.Columns(4).ColumnWidth = 90
    On Error GoTo 0
    Application.ScreenUpdating = True
    ScanFormulas = r - 1
End Function

Public Sub X_GomuluSabit()
    On Error GoTo Fail
    Say ScanFormulas("hard") & " formülde sabit sayı var. 0 ve 1 sayılmadı."
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub
Public Sub X_Volatile()
    On Error GoTo Fail
    Say ScanFormulas("vol") & " formül her hesapta yenileniyor."
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub
Public Sub X_EnUzun()
    Dim n As Long
    On Error GoTo Fail
    n = ScanFormulas("long")
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub

Public Sub X_HataOzeti()
    Dim wb As Object, ws As Object, rep As Object, c As Object, fc As Object, kinds As Variant, codes As Variant, cnt(0 To 6) As Long, i As Long, t As String, first(0 To 6) As String, r As Long
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    codes = Array(2042, 2015, 2023, 2007, 2029, 2036, 2000)
    kinds = Array("#N/A", "#VALUE!", "#REF!", "#DIV/0!", "#NAME?", "#NUM!", "#NULL!")
    For Each ws In wb.Worksheets
        Set fc = FormulaCells(ws)
        If Not fc Is Nothing Then
            For Each c In fc.Cells
                If IsError(c.Value) Then
                    t = CStr(c.Value)
                    For i = 0 To 6
                        If InStr(t, CStr(codes(i))) > 0 Then
                            cnt(i) = cnt(i) + 1
                            If Len(first(i)) = 0 Then first(i) = ws.Name & "!" & c.Address(False, False)
                            Exit For
                        End If
                    Next i
                End If
            Next c
        End If
    Next ws
    Set rep = NewReport("Hata özeti")
    HeaderAt rep, 1, Array("Hata", "Adet", "İlk görüldüğü yer")
    r = 1
    For i = 0 To 6
        r = r + 1
        rep.Cells(r, 1).Value = "'" & kinds(i)
        rep.Cells(r, 2).Value = cnt(i)
        rep.Cells(r, 3).Value = "'" & first(i)
    Next i
    rep.Range("A:C").EntireColumn.AutoFit
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_DisBaglanti()
    Dim wb As Object, links As Variant, rep As Object, i As Long
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    links = wb.LinkSources(1)
    If IsEmpty(links) Then
        Say "Dosyada dış bağlantı yok."
        Exit Sub
    End If
    Set rep = NewReport("Dış bağlantılar")
    HeaderAt rep, 1, Array("Bağlantı")
    For i = LBound(links) To UBound(links)
        rep.Cells(i - LBound(links) + 2, 1).Value = "'" & links(i)
    Next i
    rep.Columns(1).AutoFit
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_BaglantiKir()
    Dim wb As Object, links As Variant, i As Long, n As Long
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    links = wb.LinkSources(1)
    If IsEmpty(links) Then
        Say "Dosyada dış bağlantı yok."
        Exit Sub
    End If
    n = UBound(links) - LBound(links) + 1
    If Not AskYesUI(n & " dış bağlantı kırılacak. Bu formüller değere dönecek ve geri alınamaz. Devam edilsin mi?") Then Exit Sub
    For i = LBound(links) To UBound(links)
        wb.BreakLink Name:=links(i), Type:=1
    Next i
    Say n & " bağlantı kırıldı."
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_GizliSatirSutun()
    Dim wb As Object, ws As Object, rep As Object, r As Long, i As Long, ur As Object
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Application.ScreenUpdating = False
    Set rep = NewReport("Gizli satır sütun")
    HeaderAt rep, 1, Array("Sayfa", "Tür", "Numara")
    r = 1
    For Each ws In wb.Worksheets
        If ws.Name <> rep.Name And ws.Visible = -1 Then
            Set ur = ws.UsedRange
            For i = ur.Row To ur.Row + ur.Rows.Count - 1
                If ws.Rows(i).Hidden Then
                    r = r + 1
                    rep.Cells(r, 1).Value = "'" & ws.Name
                    rep.Cells(r, 2).Value = "Satır"
                    rep.Cells(r, 3).Value = i
                End If
            Next i
            For i = ur.Column To ur.Column + ur.Columns.Count - 1
                If ws.Columns(i).Hidden Then
                    r = r + 1
                    rep.Cells(r, 1).Value = "'" & ws.Name
                    rep.Cells(r, 2).Value = "Sütun"
                    rep.Cells(r, 3).Value = "'" & ColLetters(i)
                End If
            Next i
        End If
    Next ws
    rep.Range("A:C").EntireColumn.AutoFit
    Application.ScreenUpdating = True
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub

Public Sub X_GizliSayfaListe()
    Dim wb As Object, ws As Object, rep As Object, r As Long
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    For Each ws In wb.Sheets
        If ws.Visible <> -1 Then r = r + 1
    Next ws
    If r = 0 Then
        Say "Gizli sayfa yok."
        Exit Sub
    End If
    Set rep = NewReport("Gizli sayfalar")
    HeaderAt rep, 1, Array("Sayfa", "Durum")
    r = 1
    For Each ws In wb.Sheets
        If ws.Visible <> -1 Then
            r = r + 1
            rep.Cells(r, 1).Value = "'" & ws.Name
            rep.Cells(r, 2).Value = IIf(ws.Visible = 2, "Çok gizli", "Gizli")
        End If
    Next ws
    rep.Range("A:B").EntireColumn.AutoFit
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_BirlesikSec()
    Dim ws As Object, c As Object, u As Object, n As Long
    On Error GoTo Fail
    Set ws = Application.ActiveSheet
    For Each c In ws.UsedRange.Cells
        If c.MergeCells Then
            If c.Address = c.MergeArea.Cells(1, 1).Address Then
                n = n + 1
                If u Is Nothing Then
                    Set u = c.MergeArea
                Else
                    Set u = Application.Union(u, c.MergeArea)
                End If
            End If
        End If
    Next c
    If n = 0 Then
        Say "Bu sayfada birleştirilmiş hücre yok."
    Else
        u.Select
        Say n & " birleştirilmiş alan seçildi. Çözmek için Birleştirilmişleri çöz komutunu kullanabilirsin."
    End If
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_AdListesi()
    Dim wb As Object, rep As Object, n As Object, r As Long, bad As Long, st As String, ref As String
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    If wb.Names.Count = 0 Then
        Say "Dosyada adlandırılmış aralık yok."
        Exit Sub
    End If
    Set rep = NewReport("Adlar")
    HeaderAt rep, 1, Array("Ad", "Başvuru", "Görünür", "Durum")
    r = 1
    For Each n In wb.Names
        r = r + 1
        ref = n.RefersTo
        st = IIf(InStr(ref, "#REF!") > 0, "Bozuk", "Sağlam")
        If st = "Bozuk" Then bad = bad + 1
        rep.Cells(r, 1).Value = "'" & n.Name
        rep.Cells(r, 2).Value = "'" & ref
        rep.Cells(r, 3).Value = IIf(n.Visible, "Evet", "Hayır")
        rep.Cells(r, 4).Value = st
    Next n
    rep.Range("A:D").EntireColumn.AutoFit
    Say (r - 1) & " ad listelendi, " & bad & " tanesi bozuk."
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_DogrulamaIhlal()
    Dim ws As Object, vc As Object, c As Object, u As Object, n As Long
    On Error GoTo Fail
    Set ws = Application.ActiveSheet
    On Error Resume Next
    Set vc = ws.UsedRange.SpecialCells(-4174)
    On Error GoTo Fail
    If vc Is Nothing Then
        Say "Bu sayfada veri doğrulama kuralı yok."
        Exit Sub
    End If
    For Each c In vc.Cells
        If Not IsEmpty(c.Value) Then
            If Not c.Validation.Value Then
                n = n + 1
                If u Is Nothing Then
                    Set u = c
                Else
                    Set u = Application.Union(u, c)
                End If
            End If
        End If
    Next c
    If n = 0 Then
        Say "Kurala uymayan hücre yok."
    Else
        u.Select
        Say n & " hücre kurala uymuyor. Hepsi seçildi."
    End If
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_Dongusel()
    Dim wb As Object, ws As Object, c As Object, s As String, n As Long
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    For Each ws In wb.Worksheets
        Set c = Nothing
        On Error Resume Next
        Set c = ws.CircularReference
        On Error GoTo Fail
        If Not c Is Nothing Then
            n = n + 1
            s = s & ws.Name & "!" & c.Address(False, False) & vbCrLf
        End If
    Next ws
    If n = 0 Then
        Say "Döngüsel başvuru yok."
    Else
        Say "Döngüsel başvuru bulunan sayfalarda ilk hücre:" & vbCrLf & s
    End If
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_OncuIz()
    On Error GoTo Fail
    Application.ActiveCell.ShowPrecedents
    Exit Sub
Fail:
    Oops
End Sub
Public Sub X_ArdilIz()
    On Error GoTo Fail
    Application.ActiveCell.ShowDependents
    Exit Sub
Fail:
    Oops
End Sub
Public Sub X_IzTemizle()
    On Error GoTo Fail
    Application.ActiveSheet.ClearArrows
    Exit Sub
Fail:
    Oops
End Sub
Public Sub X_FormulGoster()
    On Error GoTo Fail
    Application.ActiveWindow.DisplayFormulas = Not Application.ActiveWindow.DisplayFormulas
    Exit Sub
Fail:
    Oops
End Sub

' ---------- Pratik araçlar ----------

Public Sub X_RenkSec()
    Dim ref As Object, target As Object, col As Long, ans As String, hx As String
    On Error GoTo Fail
    Set target = Application.Selection
    Set ref = AskCellUI("Rengi alınacak hücreyi seç.")
    If ref Is Nothing Then Exit Sub
    col = ref.Interior.Color
    hx = "#" & Right$("0" & Hex$(col And 255), 2) & Right$("0" & Hex$((col \ 256) And 255), 2) & Right$("0" & Hex$((col \ 65536) And 255), 2)
    If Not AskTextUI("Renk kodu: " & hx & vbCrLf & "1 = Seçili alanın dolgusuna uygula" & vbCrLf & "2 = Seçili alanın yazısına uygula" & vbCrLf & "3 = Yalnız kodu göster", "1", ans) Then Exit Sub
    Select Case Trim$(ans)
        Case "1": target.Interior.Color = col
        Case "2": target.Font.Color = col
    End Select
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_OnayKutusu()
    Dim rng As Object, c As Object, ws As Object, cb As Object, n As Long
    On Error GoTo Fail
    Set rng = Application.Selection
    Set ws = rng.Worksheet
    If rng.Cells.Count > 500 Then
        Say "En çok 500 hücre seç."
        Exit Sub
    End If
    Application.ScreenUpdating = False
    For Each c In rng.Cells
        Set cb = ws.CheckBoxes.Add(c.Left + 2, c.Top, 16, c.Height)
        cb.Caption = ""
        cb.LinkedCell = c.Address(True, True, 1, True)
        cb.Placement = 1
        n = n + 1
    Next c
    Application.ScreenUpdating = True
    Say n & " onay kutusu eklendi. Hücre değeri işaretliyse DOĞRU, değilse YANLIŞ olur."
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub

Public Sub X_Icindekiler()
    Dim wb As Object, ws As Object, toc As Object, r As Long
    On Error GoTo Fail
    Set wb = Application.ActiveWorkbook
    Set toc = NewReport("İçindekiler")
    toc.Move Before:=wb.Sheets(1)
    Set toc = wb.Sheets(1)
    HeaderAt toc, 1, Array("Sayfa", "Satır", "Sütun")
    r = 1
    For Each ws In wb.Worksheets
        If ws.Name <> toc.Name And ws.Visible = -1 Then
            r = r + 1
            toc.Hyperlinks.Add Anchor:=toc.Cells(r, 1), Address:="", SubAddress:="'" & Replace(ws.Name, "'", "''") & "'!A1", TextToDisplay:=ws.Name
            toc.Cells(r, 2).Value = ws.UsedRange.Rows.Count
            toc.Cells(r, 3).Value = ws.UsedRange.Columns.Count
        End If
    Next ws
    toc.Range("A:C").EntireColumn.AutoFit
    toc.Activate
    Exit Sub
Fail:
    Oops
End Sub

Public Sub X_AcilirListe()
    Dim target As Object, ans As String, src As Object, p As Variant, wb As Object, ws As Object, c0 As Long, i As Long, ref As String
    On Error GoTo Fail
    Set target = Application.Selection
    Set wb = target.Worksheet.Parent
    If Not AskTextUI("Liste nereden gelsin?" & vbCrLf & "1 = Bir sütundaki benzersiz değerler" & vbCrLf & "2 = Kendim yazayım (noktalı virgülle ayır)", "1", ans) Then Exit Sub
    Set ws = FindInBook(target.Worksheet, "Panom_Listeler")
    If ws Is Nothing Then
        Set ws = wb.Worksheets.Add(After:=wb.Worksheets(wb.Worksheets.Count))
        ws.Name = "Panom_Listeler"
        ws.Visible = 0
        target.Worksheet.Activate
        target.Select
    End If
    c0 = 1
    Do While Len(CStr(ws.Cells(1, c0).Value)) > 0
        c0 = c0 + 1
    Loop
    If Trim$(ans) = "2" Then
        If Not AskTextUI("Değerleri yaz. Örnek: Evet;Hayır;Belki", "", ans) Then Exit Sub
        p = Split(ans, ";")
        For i = 0 To UBound(p)
            ws.Cells(i + 1, c0).Value = "'" & Trim$(p(i))
        Next i
        ref = "='" & ws.Name & "'!" & ws.Range(ws.Cells(1, c0), ws.Cells(UBound(p) + 1, c0)).Address
    Else
        Set src = AskCellUI("Değerlerin bulunduğu sütundan bir hücre seç.")
        If src Is Nothing Then Exit Sub
        ref = ListFromColumn(src, ws, c0)
        If Len(ref) = 0 Then
            Say "Bu sütunda değer yok."
            Exit Sub
        End If
    End If
    target.Validation.Delete
    target.Validation.Add Type:=3, AlertStyle:=1, Formula1:=ref
    target.Validation.InCellDropdown = True
    Exit Sub
Fail:
    Oops
End Sub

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

Public Function Utf8Bytes(ByVal s As String) As Variant
    Dim out() As Byte, n As Long, i As Long, c As Long, c2 As Long
    If Len(s) = 0 Then
        ReDim out(0 To 0)
        Utf8Bytes = out
        Exit Function
    End If
    ReDim out(0 To Len(s) * 4)
    i = 1
    Do While i <= Len(s)
        c = AscW(Mid$(s, i, 1)) And 65535
        If c >= 55296 And c <= 56319 And i < Len(s) Then
            c2 = AscW(Mid$(s, i + 1, 1)) And 65535
            c = 65536 + (c - 55296) * 1024 + (c2 - 56320)
            i = i + 1
        End If
        If c < 128 Then
            out(n) = c
            n = n + 1
        ElseIf c < 2048 Then
            out(n) = 192 + c \ 64
            out(n + 1) = 128 + (c And 63)
            n = n + 2
        ElseIf c < 65536 Then
            out(n) = 224 + c \ 4096
            out(n + 1) = 128 + ((c \ 64) And 63)
            out(n + 2) = 128 + (c And 63)
            n = n + 3
        Else
            out(n) = 240 + c \ 262144
            out(n + 1) = 128 + ((c \ 4096) And 63)
            out(n + 2) = 128 + ((c \ 64) And 63)
            out(n + 3) = 128 + (c And 63)
            n = n + 4
        End If
        i = i + 1
    Loop
    ReDim Preserve out(0 To n - 1)
    Utf8Bytes = out
End Function

Private Function QrRawModules(ByVal v As Long) As Long
    Dim r As Long, a As Long
    r = (16 * v + 128) * v + 64
    If v >= 2 Then
        a = v \ 7 + 2
        r = r - (25 * a - 10) * a + 55
        If v >= 7 Then r = r - 36
    End If
    QrRawModules = r
End Function

Private Function QrEccPerBlock(ByVal v As Long) As Long
    QrEccPerBlock = Array(0, 10, 16, 26, 18, 24, 16, 18, 22, 22, 26, 30, 22, 22, 24, 24, 28, 28, 26, 26, 26, 26, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28, 28)(v)
End Function
Private Function QrBlocks(ByVal v As Long) As Long
    QrBlocks = Array(0, 1, 1, 1, 2, 2, 4, 4, 4, 5, 5, 5, 8, 9, 9, 10, 10, 11, 13, 14, 16, 17, 17, 18, 20, 21, 23, 25, 26, 28, 29, 31, 33, 35, 37, 38, 40, 43, 45, 47, 49)(v)
End Function
Private Function GfMul(ByVal x As Long, ByVal y As Long) As Long
    Dim z As Long, i As Long
    For i = 7 To 0 Step -1
        z = (z * 2) Xor (((z \ 128) And 1) * 285)
        If ((y \ (2 ^ i)) And 1) <> 0 Then z = z Xor x
    Next i
    GfMul = z And 255
End Function

' Sonuç: 1 siyah, 0 beyaz. Boyut size x size.
Public Function QrMatrix(ByVal txt As String, ByRef size As Long) As Variant
    Dim d() As Byte, nD As Long, v As Long, cap As Long, ccBits As Long, bits() As Byte, nB As Long, i As Long, j As Long, found As Boolean
    d = Utf8Bytes(txt)
    nD = UBound(d) + 1
    For v = 1 To 40
        cap = QrRawModules(v) \ 8 - QrEccPerBlock(v) * QrBlocks(v)
        ccBits = IIf(v <= 9, 8, 16)
        If 4 + ccBits + nD * 8 <= cap * 8 Then
            found = True
            Exit For
        End If
    Next v
    If Not found Then Exit Function
    ReDim bits(0 To cap * 8 + 16)
    QrAdd bits, nB, 4, 4
    QrAdd bits, nB, nD, ccBits
    For i = 0 To nD - 1
        QrAdd bits, nB, CLng(d(i)), 8
    Next i
    j = cap * 8 - nB
    If j > 4 Then j = 4
    QrAdd bits, nB, 0, j
    QrAdd bits, nB, 0, (8 - nB Mod 8) Mod 8
    Dim pad As Long
    pad = 236
    Do While nB < cap * 8
        QrAdd bits, nB, pad, 8
        pad = IIf(pad = 236, 17, 236)
    Loop
    Dim cw() As Long, final() As Long
    ReDim cw(0 To cap - 1)
    For i = 0 To cap - 1
        For j = 0 To 7
            cw(i) = cw(i) * 2 + bits(i * 8 + j)
        Next j
    Next i
    QrInterleave cw, v, final
    Dim sz As Long, m() As Byte, fx() As Byte
    sz = v * 4 + 17
    ReDim m(0 To sz - 1, 0 To sz - 1)
    ReDim fx(0 To sz - 1, 0 To sz - 1)
    QrPatterns m, fx, v, sz
    QrPlace m, fx, final, sz
    Dim bestM As Long, bestP As Double, p As Double, k As Long
    bestP = 1E+30
    For k = 0 To 7
        QrApplyMask m, fx, sz, k
        QrFormat m, fx, sz, k
        p = QrPenalty(m, sz)
        If p < bestP Then
            bestP = p
            bestM = k
        End If
        QrApplyMask m, fx, sz, k
    Next k
    QrApplyMask m, fx, sz, bestM
    QrFormat m, fx, sz, bestM
    size = sz
    QrMatrix = m
End Function

Private Sub QrAdd(ByRef bits() As Byte, ByRef n As Long, ByVal val1 As Long, ByVal cnt As Long)
    Dim i As Long
    For i = cnt - 1 To 0 Step -1
        bits(n) = (val1 \ (2 ^ i)) And 1
        n = n + 1
    Next i
End Sub

Private Sub QrInterleave(ByRef cw() As Long, ByVal v As Long, ByRef final() As Long)
    Dim nb As Long, ec As Long, raw As Long, nShort As Long, shortLen As Long, gen() As Long, i As Long, j As Long, k As Long, b As Long, pos As Long, blen As Long, res() As Long, blocks() As Long, n As Long, f As Long, root As Long
    nb = QrBlocks(v)
    ec = QrEccPerBlock(v)
    raw = QrRawModules(v) \ 8
    nShort = nb - raw Mod nb
    shortLen = raw \ nb
    ReDim gen(0 To ec - 1)
    gen(ec - 1) = 1
    root = 1
    For i = 0 To ec - 1
        For j = 0 To ec - 1
            gen(j) = GfMul(gen(j), root)
            If j + 1 < ec Then gen(j) = gen(j) Xor gen(j + 1)
        Next j
        root = GfMul(root, 2)
    Next i
    ReDim blocks(0 To nb - 1, 0 To shortLen)
    pos = 0
    For b = 0 To nb - 1
        blen = shortLen - ec + IIf(b < nShort, 0, 1)
        ReDim res(0 To ec - 1)
        For i = 0 To blen - 1
            blocks(b, i) = cw(pos)
            f = cw(pos) Xor res(0)
            pos = pos + 1
            For k = 0 To ec - 2
                res(k) = res(k + 1)
            Next k
            res(ec - 1) = 0
            For k = 0 To ec - 1
                res(k) = res(k) Xor GfMul(gen(k), f)
            Next k
        Next i
        For i = 0 To ec - 1
            blocks(b, shortLen + 1 - ec + i) = res(i)
        Next i
    Next b
    ReDim final(0 To raw - 1)
    For i = 0 To shortLen
        For b = 0 To nb - 1
            If i <> shortLen - ec Or b >= nShort Then
                final(n) = blocks(b, i)
                n = n + 1
            End If
        Next b
    Next i
End Sub

Private Sub QrSet(ByRef m() As Byte, ByRef fx() As Byte, ByVal x As Long, ByVal y As Long, ByVal on1 As Boolean)
    m(x, y) = IIf(on1, 1, 0)
    fx(x, y) = 1
End Sub

Private Sub QrFinder(ByRef m() As Byte, ByRef fx() As Byte, ByVal cx As Long, ByVal cy As Long, ByVal sz As Long)
    Dim dx As Long, dy As Long, d As Long
    For dy = -4 To 4
        For dx = -4 To 4
            d = IIf(Abs(dx) > Abs(dy), Abs(dx), Abs(dy))
            If cx + dx >= 0 And cx + dx < sz And cy + dy >= 0 And cy + dy < sz Then QrSet m, fx, cx + dx, cy + dy, (d <> 2 And d <> 4)
        Next dx
    Next dy
End Sub

Private Sub QrPatterns(ByRef m() As Byte, ByRef fx() As Byte, ByVal v As Long, ByVal sz As Long)
    Dim i As Long, j As Long, na As Long, pos() As Long, st As Long, dx As Long, dy As Long, d As Long, rem1 As Long, bits As Long, a As Long, b As Long
    For i = 0 To sz - 1
        QrSet m, fx, 6, i, (i Mod 2 = 0)
        QrSet m, fx, i, 6, (i Mod 2 = 0)
    Next i
    QrFinder m, fx, 3, 3, sz
    QrFinder m, fx, sz - 4, 3, sz
    QrFinder m, fx, 3, sz - 4, sz
    If v > 1 Then
        na = v \ 7 + 2
        ReDim pos(0 To na - 1)
        If v = 32 Then
            st = 26
        Else
            st = ((v * 4 + na * 2 + 1) \ (na * 2 - 2)) * 2
        End If
        pos(0) = 6
        For i = na - 1 To 1 Step -1
            pos(i) = sz - 7 - (na - 1 - i) * st
        Next i
        For i = 0 To na - 1
            For j = 0 To na - 1
                If Not ((i = 0 And j = 0) Or (i = 0 And j = na - 1) Or (i = na - 1 And j = 0)) Then
                    For dy = -2 To 2
                        For dx = -2 To 2
                            d = IIf(Abs(dx) > Abs(dy), Abs(dx), Abs(dy))
                            QrSet m, fx, pos(i) + dx, pos(j) + dy, (d <> 1)
                        Next dx
                    Next dy
                End If
            Next j
        Next i
    End If
    QrFormat m, fx, sz, 0
    If v >= 7 Then
        rem1 = v
        For i = 0 To 11
            rem1 = (rem1 * 2) Xor (((rem1 \ 2048) And 1) * 7973)
        Next i
        bits = v * 4096 + rem1
        For i = 0 To 17
            a = sz - 11 + i Mod 3
            b = i \ 3
            QrSet m, fx, a, b, ((bits \ (2 ^ i)) And 1) = 1
            QrSet m, fx, b, a, ((bits \ (2 ^ i)) And 1) = 1
        Next i
    End If
End Sub

Private Sub QrFormat(ByRef m() As Byte, ByRef fx() As Byte, ByVal sz As Long, ByVal mask As Long)
    Dim data As Long, rem1 As Long, i As Long, bits As Long
    data = mask
    rem1 = data
    For i = 0 To 9
        rem1 = (rem1 * 2) Xor (((rem1 \ 512) And 1) * 1335)
    Next i
    bits = (data * 1024 + rem1) Xor 21522
    For i = 0 To 5
        QrSet m, fx, 8, i, ((bits \ (2 ^ i)) And 1) = 1
    Next i
    QrSet m, fx, 8, 7, ((bits \ 64) And 1) = 1
    QrSet m, fx, 8, 8, ((bits \ 128) And 1) = 1
    QrSet m, fx, 7, 8, ((bits \ 256) And 1) = 1
    For i = 9 To 14
        QrSet m, fx, 14 - i, 8, ((bits \ (2 ^ i)) And 1) = 1
    Next i
    For i = 0 To 7
        QrSet m, fx, sz - 1 - i, 8, ((bits \ (2 ^ i)) And 1) = 1
    Next i
    For i = 8 To 14
        QrSet m, fx, 8, sz - 15 + i, ((bits \ (2 ^ i)) And 1) = 1
    Next i
    QrSet m, fx, 8, sz - 8, True
End Sub

Private Sub QrPlace(ByRef m() As Byte, ByRef fx() As Byte, ByRef cw() As Long, ByVal sz As Long)
    Dim right1 As Long, vert As Long, j As Long, x As Long, y As Long, upward As Boolean, i As Long, total As Long
    total = (UBound(cw) + 1) * 8
    right1 = sz - 1
    Do While right1 >= 1
        If right1 = 6 Then right1 = 5
        For vert = 0 To sz - 1
            For j = 0 To 1
                x = right1 - j
                upward = (((right1 + 1) And 2) = 0)
                y = IIf(upward, sz - 1 - vert, vert)
                If fx(x, y) = 0 And i < total Then
                    m(x, y) = (cw(i \ 8) \ (2 ^ (7 - (i Mod 8)))) And 1
                    i = i + 1
                End If
            Next j
        Next vert
        right1 = right1 - 2
    Loop
End Sub

Private Sub QrApplyMask(ByRef m() As Byte, ByRef fx() As Byte, ByVal sz As Long, ByVal k As Long)
    Dim x As Long, y As Long, inv As Boolean
    For y = 0 To sz - 1
        For x = 0 To sz - 1
            If fx(x, y) = 0 Then
                Select Case k
                    Case 0: inv = ((x + y) Mod 2 = 0)
                    Case 1: inv = (y Mod 2 = 0)
                    Case 2: inv = (x Mod 3 = 0)
                    Case 3: inv = ((x + y) Mod 3 = 0)
                    Case 4: inv = ((x \ 3 + y \ 2) Mod 2 = 0)
                    Case 5: inv = ((x * y) Mod 2 + (x * y) Mod 3 = 0)
                    Case 6: inv = (((x * y) Mod 2 + (x * y) Mod 3) Mod 2 = 0)
                    Case Else: inv = (((x + y) Mod 2 + (x * y) Mod 3) Mod 2 = 0)
                End Select
                If inv Then m(x, y) = 1 - m(x, y)
            End If
        Next x
    Next y
End Sub

Private Function QrPenalty(ByRef m() As Byte, ByVal sz As Long) As Double
    Dim x As Long, y As Long, runC As Long, c As Long, last As Long, p As Double, dark As Long, pat As Long, k As Double, dirN As Long, v As Long
    For dirN = 0 To 1
        For y = 0 To sz - 1
            runC = 0
            last = -1
            pat = 0
            For x = 0 To sz - 1
                If dirN = 0 Then
                    v = m(x, y)
                Else
                    v = m(y, x)
                End If
                If v = last Then
                    runC = runC + 1
                    If runC = 5 Then p = p + 3
                    If runC > 5 Then p = p + 1
                Else
                    last = v
                    runC = 1
                End If
                pat = ((pat * 2) And 2047) Or v
                If x >= 10 And (pat = 93 Or pat = 1488) Then p = p + 40
            Next x
        Next y
    Next dirN
    For y = 0 To sz - 2
        For x = 0 To sz - 2
            c = m(x, y)
            If c = m(x + 1, y) And c = m(x, y + 1) And c = m(x + 1, y + 1) Then p = p + 3
        Next x
    Next y
    For y = 0 To sz - 1
        For x = 0 To sz - 1
            dark = dark + m(x, y)
        Next x
    Next y
    k = Abs(dark * 20 - sz * sz * 10) / (sz * sz)
    p = p + Int(k) * 10
    QrPenalty = p
End Function

Private Function Code128Patterns() As Variant
    Dim s As String
    s = "212222,222122,222221,121223,121322,131222,122213,122312,132212,221213,221312,231212,112232,122132,122231,113222,123122,123221,223211,221132,221231,213212,223112,312131,311222,321122,321221,312212,322112,322211,212123,212321,232121,111323,131123,131321,112313,132113,132311,211313,231113,231311,112133,112331,132131,113123,113321,133121,313121,211331,"
    s = s & "231131,213113,213311,213131,311123,311321,331121,312113,312311,332111,314111,221411,431111,111224,111422,121124,121421,141122,141221,112214,112412,122114,122411,142112,142211,241211,221114,413111,241112,134111,111242,121142,121241,114212,124112,124211,411212,421112,421211,212141,214121,412121,111143,111341,131141,114113,114311,411113,411311,113141,"
    s = s & "114131,311141,411131,211412,211214,211232,2331112"
    Code128Patterns = Split(s, ",")
End Function

' Modül dizisi: "1" çizgi, "0" boşluk. Kodlanamazsa boş döner.
Public Function Code128Modules(ByVal txt As String) As String
    Dim pats As Variant, codes() As Long, n As Long, i As Long, sum1 As Long, allD As Boolean, c As Long, out As String, j As Long, p As String, w As Long, bar As Boolean
    If Len(txt) = 0 Then Exit Function
    pats = Code128Patterns()
    allD = (Len(txt) >= 2 And Len(txt) Mod 2 = 0)
    For i = 1 To Len(txt)
        c = AscW(Mid$(txt, i, 1))
        If c < 32 Or c > 126 Then Exit Function
        If c < 48 Or c > 57 Then allD = False
    Next i
    ReDim codes(0 To Len(txt) + 3)
    If allD Then
        codes(0) = 105
        n = 1
        For i = 1 To Len(txt) Step 2
            codes(n) = CLng(Mid$(txt, i, 2))
            n = n + 1
        Next i
    Else
        codes(0) = 104
        n = 1
        For i = 1 To Len(txt)
            codes(n) = AscW(Mid$(txt, i, 1)) - 32
            n = n + 1
        Next i
    End If
    sum1 = codes(0)
    For i = 1 To n - 1
        sum1 = sum1 + codes(i) * i
    Next i
    codes(n) = sum1 Mod 103
    codes(n + 1) = 106
    n = n + 2
    For i = 0 To n - 1
        p = pats(codes(i))
        bar = True
        For j = 1 To Len(p)
            w = CLng(Mid$(p, j, 1))
            out = out & String$(w, IIf(bar, "1", "0"))
            bar = Not bar
        Next j
    Next i
    Code128Modules = out
End Function

' 1 bit BMP yazar: dizide 1 siyah
Public Sub WriteBmp(ByVal path As String, ByRef px() As Byte, ByVal w As Long, ByVal h As Long)
    Dim rowB As Long, total As Long, b() As Byte, x As Long, y As Long, off As Long
    rowB = ((w + 31) \ 32) * 4
    total = 62 + rowB * h
    ReDim b(0 To total - 1)
    b(0) = 66
    b(1) = 77
    PutLE b, 2, total, 4
    PutLE b, 10, 62, 4
    PutLE b, 14, 40, 4
    PutLE b, 18, w, 4
    PutLE b, 22, h, 4
    PutLE b, 26, 1, 2
    PutLE b, 28, 1, 2
    PutLE b, 34, rowB * h, 4
    PutLE b, 38, 2835, 4
    PutLE b, 42, 2835, 4
    PutLE b, 46, 2, 4
    b(54) = 255
    b(55) = 255
    b(56) = 255
    For y = 0 To h - 1
        off = 62 + (h - 1 - y) * rowB
        For x = 0 To w - 1
            If px(x, y) = 1 Then b(off + x \ 8) = b(off + x \ 8) Or (2 ^ (7 - (x Mod 8)))
        Next x
    Next y
    WriteAllBytes path, b
End Sub

Private Sub PutLE(ByRef b() As Byte, ByVal pos As Long, ByVal v As Double, ByVal cnt As Long)
    Dim i As Long, d As Double, q As Double
    d = v
    If d < 0 Then d = d + 4294967296#
    For i = 0 To cnt - 1
        q = Int(d / 256)
        b(pos + i) = d - q * 256
        d = q
    Next i
End Sub

Public Sub WriteAllBytes(ByVal path As String, ByRef b() As Byte)
    Dim f As Integer, i As Long, x As Byte
    On Error Resume Next
    Kill path
    On Error GoTo 0
    f = FreeFile
    Open path For Binary Access Write As #f
    For i = LBound(b) To UBound(b)
        x = b(i)
        Put #f, i - LBound(b) + 1, x
    Next i
    Close #f
End Sub

Public Function ReadAllBytes(ByVal path As String) As Variant
    Dim f As Integer, b() As Byte, n As Long, i As Long, x As Byte
    f = FreeFile
    Open path For Binary Access Read As #f
    n = LOF(f)
    ReDim b(0 To n - 1)
    For i = 0 To n - 1
        Get #f, i + 1, x
        b(i) = x
    Next i
    Close #f
    ReadAllBytes = b
End Function

Public Sub QrToBmp(ByVal txt As String, ByVal path As String, ByVal scale1 As Long)
    Dim m() As Byte, sz As Long, w As Long, px() As Byte, x As Long, y As Long, i As Long, j As Long, q As Long
    m = QrMatrix(txt, sz)
    If sz = 0 Then Err.Raise 5, , "Metin QR kod için çok uzun."
    q = 4
    w = (sz + q * 2) * scale1
    ReDim px(0 To w - 1, 0 To w - 1)
    For y = 0 To sz - 1
        For x = 0 To sz - 1
            If m(x, y) = 1 Then
                For i = 0 To scale1 - 1
                    For j = 0 To scale1 - 1
                        px((x + q) * scale1 + i, (y + q) * scale1 + j) = 1
                    Next j
                Next i
            End If
        Next x
    Next y
    WriteBmp path, px, w, w
End Sub

Public Function BarToBmp(ByVal txt As String, ByVal path As String, ByVal scale1 As Long, ByVal hgt As Long) As Boolean
    Dim s As String, w As Long, px() As Byte, x As Long, y As Long, i As Long, q As Long, n As Long
    s = Code128Modules(txt)
    If Len(s) = 0 Then Exit Function
    q = 10
    n = Len(s)
    w = (n + q * 2) * scale1
    ReDim px(0 To w - 1, 0 To hgt - 1)
    For x = 1 To n
        If Mid$(s, x, 1) = "1" Then
            For i = 0 To scale1 - 1
                For y = 0 To hgt - 1
                    px((x - 1 + q) * scale1 + i, y) = 1
                Next y
            Next i
        End If
    Next x
    WriteBmp path, px, w, hgt
    BarToBmp = True
End Function

Private Sub CodeColumn(ByVal isQr As Boolean)
    Dim t As TableCtx, col As Long, dest As Long, r As Long, v As Variant, tmp As String, sh As Object, n As Long, skip As Long, pW As Double, pH As Double, c As Object, cnt As Long, nm As String, ok As Boolean
    On Error GoTo Fail
    If Not GetTable(t) Then Exit Sub
    col = Application.ActiveCell.Column
    cnt = t.lastRow - t.firstRow + 1
    If cnt > 500 Then
        If Not AskYesUI(cnt & " satır var. Resim sayısı çoksa dosya büyür ve yavaşlar. İlk 500 satır için devam edilsin mi?") Then Exit Sub
        cnt = 500
    End If
    dest = t.lastCol + 1
    Do While Application.WorksheetFunction.CountA(t.ws.Columns(dest)) > 0
        dest = dest + 1
    Loop
    nm = IIf(isQr, "QR kod", "Barkod")
    t.ws.Cells(t.hdrRow, dest).Value = nm
    t.ws.Cells(t.hdrRow, dest).Font.Bold = True
    Application.ScreenUpdating = False
    tmp = TempFolder() & "otopano_kod.bmp"
    pW = IIf(isQr, 66, 170)
    pH = IIf(isQr, 66, 40)
    t.ws.Columns(dest).ColumnWidth = pW / 5.2 + 1
    For r = t.firstRow To t.firstRow + cnt - 1
        v = t.ws.Cells(r, col).Value
        ok = False
        If Not IsError(v) And Not IsEmpty(v) Then ok = (Len(CStr(v)) > 0)
        If ok Then
            If isQr Then
                QrToBmp CStr(v), tmp, 4
            Else
                ok = BarToBmp(CStr(v), tmp, 2, 80)
            End If
        End If
        If ok Then
            If t.ws.Rows(r).RowHeight < pH + 4 Then t.ws.Rows(r).RowHeight = pH + 4
            Set c = t.ws.Cells(r, dest)
            Set sh = t.ws.Shapes.AddPicture(tmp, False, True, c.Left + 2, c.Top + 2, pW, pH)
            sh.Name = IIf(isQr, "Qr_", "Bar_") & r
            sh.AlternativeText = CStr(v)
            sh.Placement = 1
            n = n + 1
        Else
            skip = skip + 1
        End If
    Next r
    On Error Resume Next
    Kill tmp
    On Error GoTo 0
    Application.ScreenUpdating = True
    Say n & " " & nm & " eklendi." & IIf(skip > 0, " Atlanan: " & skip & IIf(isQr, " (boş).", " (boş veya barkodda olmayan karakter, Türkçe harf gibi)."), "")
    Exit Sub
Fail:
    Application.ScreenUpdating = True
    Oops
End Sub

Public Sub X_QrKod()
    CodeColumn True
End Sub
Public Sub X_Barkod()
    CodeColumn False
End Sub

' ---------- Otopano sekmesi ----------

' Şeritte büyük düğmesi olan komutlar: menülerde ikinci kez gösterilmez (RibbonGroupButtons)
Private Function RibTek() As String
    RibTek = "|X_KomutAra|X_YoneticiOzeti|X_SablondanKur|X_ToplamDenetle|Otopano_Tara|G_Onerilen|G_Yaz|F_EslesmeKontrol|F_EslesmeUygula|F_EslesmeGeriAl|"
End Function

Public Sub RibbonRun(control As Object)
    RunCommand CStr(control.Tag)
End Sub

Private Function RibbonBig(ByVal id As String, ByVal label As String, ByVal cmd As String, ByVal ico As String) As String
    RibbonBig = "<button " & RibLab(id, label) & " tag=""" & cmd & """ onAction=""RibbonRun"" size=""large"" imageMso=""" & ico & """/>"
End Function

' Etiketler getLabel ile verilir: dil değişince şerit yenilenir. Türkçe etiket kimliğe göre saklanır.
Private Function RibLab(ByVal id As String, ByVal label As String) As String
    On Error Resume Next
    mRibTr.Remove id
    mRibTr.Add label, id
    On Error GoTo 0
    RibLab = "id=""" & id & """ getLabel=""RibbonLabel"""
End Function

Public Function RibbonLabelTr(ByVal id As String, ByVal tg As String) As String
    Dim x As String
    If mRibTr Is Nothing Then x = RibbonXml()
    On Error Resume Next
    RibbonLabelTr = tg
    RibbonLabelTr = mRibTr.Item(id)
    On Error GoTo 0
End Function

Private Function XmlEsc(ByVal s As String) As String
    s = Replace(s, "&", "&amp;")
    s = Replace(s, "<", "&lt;")
    s = Replace(s, ">", "&gt;")
    XmlEsc = Replace(s, """", "&quot;")
End Function

' Şerit kullanıcının sorusuna göre beş bölüm (HTML'deki sekmelerle aynı): Pano, Veriyi düzelt, Formül ve araçlar, Küp ve arşiv, Diğer araçlar.
' Her bölümde az sayıda menü; menünün içinde eski gruplar alt menü olarak durur. Hiçbir komut kaldırılmadı.
' Bölüm tanımı: menü adı ve "Grup1;Grup2" çiftleri (menü adı ayrı metin: çeviri sözlüğü onu bulsun). Hiçbir menüye yazılmamış grup "Formül yaz" menüsüne düşer.
Private Function RibbonPlan(ByVal k As Long) As Variant
    Select Case k
        Case 0: RibbonPlan = Array("Pano kur", "Pano kur (dosyalardan);Grafik ve pano", "Grafik ve şablon ekle", "Temel grafikler;Sütun ve çubuk;Çizgi ve alan;Pay ve parça;İlişki;Hedef ve kıyas;Tablo;Proje ve süreç;İnsan kaynakları;KPI;Harita;Dashboard şablonları;Raporlar", "Etkileşimler", "Etkileşimler")
        Case 1: RibbonPlan = Array("Temizle ve karşılaştır", "Temizleme;Karşılaştır", "Ayıkla ve maskele", "Ayıkla ve maskele")
        Case 2: RibbonPlan = Array("Formül yaz", "*", "Birleştir ve özetle", "Birleştir ve özetle", "Denetim", "Denetim araçları;Vurgula;Listele ve özetle", "Enflasyon ve bütçe", "Analiz", "Sırayla ekle ve senaryo", "Sırayla ekle ve senaryo")
        Case 3: RibbonPlan = Array("Küp ve arşiv", "Küp ve arşiv")
        Case 4: RibbonPlan = Array("Diğer araçlar", "Pratik")
    End Select
End Function

' Derleme bazı grup adlarını dile göre çevirir, bazılarını çevirmez: iki tarafı da aynı dile getirip karşılaştır
Private Function RibEq(ByVal a As String, ByVal b As String) As Boolean
    RibEq = (a = b) Or (LX(a) = LX(b))
End Function

' Grup bir bölüm planında adıyla geçiyor mu
Private Function RibbonPlanned(ByVal grp As String) As Boolean
    Dim k As Long, m As Variant, i As Long, nm As Variant, j As Long
    For k = 0 To 4
        m = RibbonPlan(k)
        For i = 1 To UBound(m) Step 2
            nm = Split(m(i), ";")
            For j = 0 To UBound(nm)
                If RibEq(nm(j), grp) Then
                    RibbonPlanned = True
                    Exit Function
                End If
            Next j
        Next i
    Next k
End Function

Private Function RibbonGroupButtons(ByVal grpIdx As Long, ByRef gr As Variant, ByRef items As Variant, ByRef bn As Long) As String
    Dim ids As Variant, j As Long, p As Variant, b As String, tek As String
    tek = RibTek()
    ids = Split(Split(gr(grpIdx), "|")(1), ",")
    For j = 0 To UBound(ids)
        p = Split(items(CLng(ids(j))), "|")
        ' Büyük düğmesi olan ya da başka bir düğmenin altında toplanan komut menüde ikinci kez gösterilmez
        If InStr(tek, "|" & CStr(p(0)) & "|") = 0 Then
        bn = bn + 1
        b = b & "<button " & RibLab("otoB" & bn, CStr(p(UBound(p)))) & " tag=""" & XmlEsc(CStr(p(0))) & """ onAction=""RibbonRun""/>"
        End If
    Next j
    RibbonGroupButtons = b
End Function

' Numara ve tarih derlemede html/package.json'dan yazılır (build_vba.py)
Public Function OtoSurumNo() As String
    OtoSurumNo = "@SURUM@"
End Function

Public Function RibbonXml() As String
    Dim gr As Variant, items As Variant, sec As Variant, ico As Variant, s As String, i As Long, k As Long, j As Long, g As String, bn As Long, mn As Long, b As String
    Dim menus As Variant, mp As Variant, want As Variant, w As Long, inner As String, subs As Long, lastSub As String, body As String, big As Boolean
    Dim wasEN As Boolean
    ' Etiket sözlüğü her zaman Türkçe kurulur; çeviri RibbonLabel'da yapılır. İngilizce açıkken kurulursa (derleme
    ' bazı adları LX ile sarar) sözlüğe İngilizce yazılır ve Türkçe'ye dönünce yalnız Özet grubu dönerdi (Excel denemesi, 7 Aralık).
    wasEN = OtoEN()
    If wasEN Then OtoSetLang "tr"
    Set mRibTr = New Collection
    gr = MergedGroups()
    items = CommandList()
    sec = Array("Pano", "Veriyi düzelt", "Formül ve araçlar", "Küp ve arşiv", "Diğer araçlar")
    ico = Array("ChartInsert", "ClearAll", "AutoSum", "PivotTableInsert", "HappyFace")
    s = "<customUI xmlns=""http://schemas.microsoft.com/office/2006/01/customui"" onLoad=""RibbonOnLoad""><ribbon><tabs><tab id=""otopanoTab"" label=""Otopano"">"
    s = s & "<group " & RibLab("otoGoz", "Özet") & " imageMso=""ChartInsert"">" & RibbonBig("otoAra", "Ne yapmak istiyorsun?", "X_KomutAra", "FindDialog") & RibbonBig("otoOzet", "Otomatik tasarla", "X_YoneticiOzeti", "ChartInsert") & RibbonBig("otoSablon", "Şablondan kur", "X_SablondanKur", "TableStylesGallery") & RibbonBig("otoDenet", "Toplamları denetle", "X_ToplamDenetle", "AcceptInvitation") & RibbonBig("otoOzPdf", "PDF olarak kaydet", "X_OzetPdf", "FileSaveAsPdfOrXps") & RibbonBig("otoOzSatir", "Satırları göster", "X_OzetSatirlar", "Filter") & RibbonBig("otoDil", "Türkçe / English", "X_Dil", "Translate") & "</group>"
    For k = 0 To UBound(sec)
        ' Şerit daralınca grup tek düğmeye iner: grubun kendi simgesi görünür
        b = "<group " & RibLab("otoG" & k, CStr(sec(k))) & " imageMso=""" & ico(k) & """>"
        If k = 0 Then b = b & RibbonBig("otoPano", "Dosyalardan pano kur", "Otopano_Tara", "ChartInsert") & RibbonBig("otoListe", "Tüm grafikler", "G_Onerilen", "ChartTypeAllInsertDialog") & RibbonBig("otoYaz", "Yazarak grafik iste", "G_Yaz", "AutoSum")
        ' Eşleşmenin üç komutu tek düğmede: düğmeye basınca kontrol, okundan uygula ve geri al
        If k = 1 Then b = b & "<splitButton id=""otoEslS"" size=""large""><button " & RibLab("otoEsl", "Eşleşme kontrolü") & " tag=""F_EslesmeKontrol"" onAction=""RibbonRun"" imageMso=""FindDialog""/><menu id=""otoEslM"" itemSize=""normal""><button " & RibLab("otoEsl1", "Eşleşme kontrolü: neden eşleşmiyor?") & " tag=""F_EslesmeKontrol"" onAction=""RibbonRun""/><button " & RibLab("otoEsl2", "Eşleşme düzeltmelerini uygula") & " tag=""F_EslesmeUygula"" onAction=""RibbonRun""/><button " & RibLab("otoEsl3", "Eşleşme düzeltmelerini geri al") & " tag=""F_EslesmeGeriAl"" onAction=""RibbonRun""/></menu></splitButton>"
        menus = RibbonPlan(k)
        big = (UBound(menus) = 1)
        For i = 0 To UBound(menus) Step 2
            mp = Array(menus(i), menus(i + 1))
            want = Split(mp(1), ";")
            inner = ""
            subs = 0
            For w = 0 To UBound(want)
                For j = 0 To UBound(gr)
                    g = CStr(Split(gr(j), "|")(0))
                    If (want(w) = "*" And Not RibbonPlanned(g)) Or (want(w) <> "*" And RibEq(g, CStr(want(w)))) Then
                        body = RibbonGroupButtons(j, gr, items, bn)
                        subs = subs + 1
                        lastSub = body
                        mn = mn + 1
                        inner = inner & "<menu " & RibLab("otoS" & mn, g) & " itemSize=""normal"">" & body & "</menu>"
                    End If
                Next j
            Next w
            If subs = 1 And (Len(lastSub) - Len(Replace(lastSub, "<button ", ""))) = Len("<button ") Then
                ' Tek komutluk menü yerine doğrudan düğme
                b = b & lastSub
            ElseIf subs > 0 Then
                mn = mn + 1
                ' Tek alt grup varsa ara menü yok: düğmeler doğrudan menüde
                If subs = 1 Then inner = lastSub
                b = b & "<menu " & RibLab("otoM" & mn, CStr(mp(0))) & " size=""" & IIf(big, "large", "normal") & """ imageMso=""" & ico(k) & """ itemSize=""normal"">" & inner & "</menu>"
            End If
        Next i
        ' Elindeki eklenti hangi sürüm, yenisi var mı
        If k = UBound(sec) Then b = b & "<labelControl id=""otoSurum"" label=""" & OtoSurumNo() & """/><button " & RibLab("otoYeniS", "Yeni sürüm var mı?") & " tag=""X_YeniSurum"" onAction=""RibbonRun""/>"
        s = s & b & "</group>"
    Next k
    RibbonXml = s & "</tab></tabs></ribbon></customUI>"
    If wasEN Then OtoSetLang "en"
End Function

' ---------- ZIP içine ekleme: sıkıştırılmış içeriğe dokunmaz ----------

Private Function RdU16(ByRef b() As Byte, ByVal p As Long) As Long
    RdU16 = CLng(b(p)) + CLng(b(p + 1)) * 256
End Function
Private Function RdU32(ByRef b() As Byte, ByVal p As Long) As Double
    RdU32 = CDbl(b(p)) + CDbl(b(p + 1)) * 256# + CDbl(b(p + 2)) * 65536# + CDbl(b(p + 3)) * 16777216#
End Function

' Taşma riski olmadan bit işlemleri için 16 bitlik iki parçayla çalışır
Public Function Crc32(ByRef d() As Byte) As Double
    Dim hiT(0 To 255) As Long, loT(0 To 255) As Long, i As Long, j As Long, h As Long, l As Long, n As Long, ix As Long, carry As Long
    For i = 0 To 255
        h = 0
        l = i
        For j = 0 To 7
            carry = l And 1
            l = (l \ 2) Or ((h And 1) * 32768)
            h = h \ 2
            If carry Then
                h = h Xor 60856
                l = l Xor 33568
            End If
        Next j
        hiT(i) = h
        loT(i) = l
    Next i
    h = 65535
    l = 65535
    For n = LBound(d) To UBound(d)
        ix = (l And 255) Xor d(n)
        l = ((l \ 256) Or ((h And 255) * 256)) Xor loT(ix)
        h = (h \ 256) Xor hiT(ix)
    Next n
    h = h Xor 65535
    l = l Xor 65535
    Crc32 = CDbl(h) * 65536# + CDbl(l)
End Function

Private Function ZipEntryName(ByRef b() As Byte, ByVal p As Long) As String
    Dim ln As Long, j As Long, s As String
    ln = RdU16(b, p + 28)
    For j = 0 To ln - 1
        s = s & Chr$(b(p + 46 + j))
    Next j
    ZipEntryName = s
End Function

Private Function ZipHas(ByRef b() As Byte, ByVal cdStart As Long, ByVal cnt As Long, ByVal nm As String) As Boolean
    Dim i As Long, p As Long
    p = cdStart
    For i = 1 To cnt
        If ZipEntryName(b, p) = nm Then
            ZipHas = True
            Exit Function
        End If
        p = p + 46 + RdU16(b, p + 28) + RdU16(b, p + 30) + RdU16(b, p + 32)
    Next i
End Function

Private Sub CopyB(ByRef src() As Byte, ByVal s0 As Long, ByRef dst() As Byte, ByRef d0 As Long, ByVal n As Long)
    Dim i As Long
    For i = 0 To n - 1
        dst(d0 + i) = src(s0 + i)
    Next i
    d0 = d0 + n
End Sub

Private Sub ZipLocal(ByRef o() As Byte, ByRef q As Long, ByRef nm() As Byte, ByRef data() As Byte, ByVal crc As Double)
    Dim nL As Long, dL As Long
    nL = UBound(nm) + 1
    dL = UBound(data) + 1
    PutLE o, q, 67324752#, 4
    PutLE o, q + 4, 20, 2
    PutLE o, q + 6, 2048, 2
    PutLE o, q + 8, 0, 2
    PutLE o, q + 10, 0, 2
    PutLE o, q + 12, 33, 2
    PutLE o, q + 14, crc, 4
    PutLE o, q + 18, dL, 4
    PutLE o, q + 22, dL, 4
    PutLE o, q + 26, nL, 2
    PutLE o, q + 28, 0, 2
    q = q + 30
    CopyB nm, 0, o, q, nL
    CopyB data, 0, o, q, dL
End Sub

Private Sub ZipCentral(ByRef o() As Byte, ByRef q As Long, ByRef nm() As Byte, ByVal dL As Long, ByVal crc As Double, ByVal off As Long)
    Dim nL As Long
    nL = UBound(nm) + 1
    PutLE o, q, 33639248#, 4
    PutLE o, q + 4, 20, 2
    PutLE o, q + 6, 20, 2
    PutLE o, q + 8, 2048, 2
    PutLE o, q + 10, 0, 2
    PutLE o, q + 12, 0, 2
    PutLE o, q + 14, 33, 2
    PutLE o, q + 16, crc, 4
    PutLE o, q + 20, dL, 4
    PutLE o, q + 24, dL, 4
    PutLE o, q + 28, nL, 2
    PutLE o, q + 30, 0, 2
    PutLE o, q + 32, 0, 2
    PutLE o, q + 34, 0, 2
    PutLE o, q + 36, 0, 2
    PutLE o, q + 38, 0, 4
    PutLE o, q + 42, off, 4
    q = q + 46
    CopyB nm, 0, o, q, nL
End Sub

' xlam dosyasına sekme tanımını ekler. _rels/.rels yeniden yazılır, diğer parçalar olduğu gibi kopyalanır.
Public Function ZipInjectRibbon(ByVal inPath As String, ByVal outPath As String) As Boolean
    Dim b() As Byte, o() As Byte, n As Long, e As Long, cnt As Long, cdS As Long, i As Long, p As Long, s As String, off As Long, q As Long, offs() As Long, relsOff As Long, cdPos() As Long, skipCd As Long, endRels As Long, ln As Long
    Dim relTxt As String, ns As String, ui() As Byte, rel() As Byte, n1() As Byte, n2() As Byte, c1 As Double, c2 As Double, offRel As Long, offUi As Long, newCd As Long, delta As Long, cdLen As Long
    b = ReadAllBytes(inPath)
    n = UBound(b) + 1
    e = n - 22
    Do While e >= 0
        If b(e) = 80 And b(e + 1) = 75 And b(e + 2) = 5 And b(e + 3) = 6 Then Exit Do
        e = e - 1
    Loop
    If e < 0 Then Exit Function
    cnt = RdU16(b, e + 10)
    cdS = RdU32(b, e + 16)
    If Not ZipHas(b, cdS, cnt, "xl/workbook.xml") Then Exit Function
    ReDim offs(0 To cnt)
    ReDim cdPos(0 To cnt)
    p = cdS
    relsOff = -1
    skipCd = -1
    For i = 0 To cnt - 1
        cdPos(i) = p
        offs(i) = RdU32(b, p + 42)
        s = ZipEntryName(b, p)
        If s = "_rels/.rels" Then
            relsOff = offs(i)
            skipCd = i
        ElseIf s = "customUI/customUI.xml" Then
            Exit Function
        End If
        p = p + 46 + RdU16(b, p + 28) + RdU16(b, p + 30) + RdU16(b, p + 32)
    Next i
    If relsOff < 0 Then Exit Function
    endRels = cdS
    For i = 0 To cnt - 1
        If offs(i) > relsOff And offs(i) < endRels Then endRels = offs(i)
    Next i
    ns = "http://schemas.openxmlformats.org/officeDocument/2006/relationships"
    relTxt = "<?xml version=""1.0"" encoding=""UTF-8"" standalone=""yes""?><Relationships xmlns=""http://schemas.openxmlformats.org/package/2006/relationships"">"
    relTxt = relTxt & "<Relationship Id=""rId1"" Type=""" & ns & "/officeDocument"" Target=""xl/workbook.xml""/>"
    If ZipHas(b, cdS, cnt, "docProps/core.xml") Then relTxt = relTxt & "<Relationship Id=""rId2"" Type=""http://schemas.openxmlformats.org/package/2006/relationships/metadata/core-properties"" Target=""docProps/core.xml""/>"
    If ZipHas(b, cdS, cnt, "docProps/app.xml") Then relTxt = relTxt & "<Relationship Id=""rId3"" Type=""" & ns & "/extended-properties"" Target=""docProps/app.xml""/>"
    If ZipHas(b, cdS, cnt, "docProps/custom.xml") Then relTxt = relTxt & "<Relationship Id=""rId4"" Type=""" & ns & "/custom-properties"" Target=""docProps/custom.xml""/>"
    relTxt = relTxt & "<Relationship Id=""rIdOto"" Type=""http://schemas.microsoft.com/office/2006/relationships/ui/extensibility"" Target=""customUI/customUI.xml""/></Relationships>"
    rel = Utf8Bytes(relTxt)
    ui = Utf8Bytes("<?xml version=""1.0"" encoding=""UTF-8""?>" & RibbonXml())
    n1 = Utf8Bytes("_rels/.rels")
    n2 = Utf8Bytes("customUI/customUI.xml")
    c1 = Crc32(rel)
    c2 = Crc32(ui)
    ReDim o(0 To n + UBound(rel) + UBound(ui) + 400)
    q = 0
    CopyB b, 0, o, q, relsOff
    CopyB b, endRels, o, q, cdS - endRels
    delta = endRels - relsOff
    offRel = q
    ZipLocal o, q, n1, rel, c1
    offUi = q
    ZipLocal o, q, n2, ui, c2
    newCd = q
    For i = 0 To cnt - 1
        ln = 46 + RdU16(b, cdPos(i) + 28) + RdU16(b, cdPos(i) + 30) + RdU16(b, cdPos(i) + 32)
        If i <> skipCd Then
            off = offs(i)
            If off > relsOff Then off = off - delta
            CopyB b, cdPos(i), o, q, ln
            PutLE o, q - ln + 42, off, 4
        End If
    Next i
    ZipCentral o, q, n1, UBound(rel) + 1, c1, offRel
    ZipCentral o, q, n2, UBound(ui) + 1, c2, offUi
    cdLen = q - newCd
    PutLE o, q, 101010256#, 4
    PutLE o, q + 4, 0, 2
    PutLE o, q + 6, 0, 2
    PutLE o, q + 8, cnt + 1, 2
    PutLE o, q + 10, cnt + 1, 2
    PutLE o, q + 12, cdLen, 4
    PutLE o, q + 16, newCd, 4
    PutLE o, q + 20, 0, 2
    q = q + 22
    ReDim Preserve o(0 To q - 1)
    WriteAllBytes outPath, o
    ZipInjectRibbon = True
End Function

Private Function K2AskMore(ByRef sp As GSpec, ByVal id As String, ByVal nd As String, ByRef okFlag As Long) As Boolean
    Dim c As Long, fl As String, ml As String, list As String, idx() As Long, n As Long, ans As String, mid As String, k As Long
    okFlag = 0
    Select Case nd
        Case "yraw"
            K2AskMore = True
            If PickCol(K_NUM, "Hangi sayı sütunu?", False, "", sp.Y) Then okFlag = 1
        Case "nums"
            K2AskMore = True
            okFlag = 1
        Case "xdd"
            K2AskMore = True
            If Not PickCol(K_CAT, "İş veya görev sütunu?", False, "", sp.X) Then Exit Function
            If Not PickCol(K_DATE, "Başlangıç tarihi?", False, "", sp.X2) Then Exit Function
            If Not PickCol(K_DATE, "Bitiş tarihi?", False, sp.X2, sp.X3) Then Exit Function
            okFlag = 1
        Case "gen", "gennum"
            K2AskMore = True
            c = FirstGenderCol(fl, ml)
            If c = 0 Then
                Say "Tabloda cinsiyet sütunu bulunamadı. Değerler Kadın ve Erkek olmalı."
                Exit Function
            End If
            sp.X = mPNames(c)
            sp.Agg = "count"
            If nd = "gennum" Then
                If Not PickCol(K_NUM, "Yaş sütunu?", False, "", sp.Y) Then Exit Function
            End If
            okFlag = 1
        Case "gmap"
            K2AskMore = True
            mid = K2MapId(id)
            For c = 1 To mPN
                If mPKind(c) = K_CAT And Len(mPVals(c)) > 0 Then
                    If GeoFitShare(mPVals(c), mid) >= 0.6 Or (mid = "tr" And RegionShare(mPVals(c)) >= 0.6) Then
                        sp.X = mPNames(c)
                        Exit For
                    End If
                End If
            Next c
            If Len(sp.X) = 0 Then
                Say "Tabloda bu haritanın bölge adlarıyla eşleşen bir sütun bulunamadı. Adlar haritadakiyle aynı olmalı."
                Exit Function
            End If
            If Not PickCol(K_NUM, "Değer sütunu?", True, "", sp.Y) Then Exit Function
            If Len(sp.Y) = 0 Then
                sp.Agg = "count"
            Else
                sp.Agg = IIf(mPSum(ProfileIndex(sp.Y)), "sum", "mean")
            End If
            okFlag = 1
    End Select
End Function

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

Private Sub RepTopic(ByVal ws As Object, ByVal wsH As Object, ByRef r As Long, ByVal id As String)
    Dim m As Long, d As Long, t As Long, yy As String, ag As String, x1 As String, words As String, dims As String, g As Long, c As Long, fl As String, ml As String, gl As Long
    Select Case id
        Case "satis": words = "ciro,satis,gelir,tutar": dims = "urun,kategori,musteri,bolge,sehir"
        Case "finans": words = "gider,maliyet,opex,kar,tutar": dims = "kalem,hesap,departman,birim"
        Case "ik": words = "maas,ucret,kidem,yas": dims = "departman,birim,unvan"
        Case "stok": words = "stok,adet,miktar,deger": dims = "urun,kategori,depo"
        Case "projerap": words = "butce,maliyet,sure,ilerleme": dims = "proje,gorev,durum,sorumlu"
    End Select
    ' Önce değer, sonra başlık (Otorol)
    Select Case id
        Case "satis": m = RpPickM(words, "money"): d = RpPickD(dims, "entity", 0)
        Case "stok": m = RpPickM(words, "value"): d = RpPickD(dims, "entity", 0)
        Case "ik": m = RpPickM(words, "level"): d = RpPickD(dims, "group", 0)
        Case Else: m = RpPickM(words, "money"): d = RpPickD(dims, "group", 0)
    End Select
    t = FirstDateCol()
    If m > 0 Then
        yy = mPNames(m)
        ag = IIf(mPSum(m), "sum", "mean")
    Else
        ag = "count"
    End If
    If d > 0 Then x1 = mPNames(d)
    RepTitle ws, r, "Özet"
    ws.Cells(r, 1).Value = "Kayıt"
    ws.Cells(r, 2).Formula = "=ROWS(" & SrcRef(1) & ")"
    r = r + 1
    If m > 0 Then
        ws.Cells(r, 1).Value = "'" & AggName(ag) & " " & yy
        ws.Cells(r, 2).Formula = "=" & TotF(yy, ag)
        ws.Cells(r, 2).NumberFormat = "#,##0.##"
        r = r + 2
    End If
    Select Case id
        Case "satis"
            If t > 0 Then
                RepTitle ws, r, "Satış seyri"
                RepChart ws, wsH, r, "tLine", mPNames(t), "", yy, "", ag
                RepTitle ws, r, "Yıllara göre"
                RepChart ws, wsH, r, "yoy", mPNames(t), "", yy, "", ag
            End If
            If d > 0 Then
                RepTitle ws, r, x1 & " sıralaması"
                RepChart ws, wsH, r, "tBar", x1, "", yy, "", ag
                If m > 0 Then
                    RepTitle ws, r, "Yoğunlaşma"
                    RepChart ws, wsH, r, "pareto", x1, "", yy, "", "sum"
                End If
            End If
        Case "finans"
            If t > 0 Then
                RepTitle ws, r, "Dönem seyri"
                RepChart ws, wsH, r, "tLine", mPNames(t), "", yy, "", ag
            End If
            If d > 0 And m > 0 Then
                RepTitle ws, r, "Kalem etkisi"
                RepChart ws, wsH, r, "waterfall", x1, "", yy, "", "sum"
            End If
            If t > 0 Then
                RepTitle ws, r, "Kümülatif"
                RepChart ws, wsH, r, "cumul", mPNames(t), "", yy, "", ag
            End If
        Case "ik"
            g = FirstGenderCol(fl, ml)
            If g > 0 Then
                ws.Cells(r, 1).Value = "Kadın"
                ws.Cells(r, 2).Formula = "=COUNTIF(" & SrcRef(g) & "," & Lit(fl) & ")"
                ws.Cells(r + 1, 1).Value = "Erkek"
                ws.Cells(r + 1, 2).Formula = "=COUNTIF(" & SrcRef(g) & "," & Lit(ml) & ")"
                r = r + 3
                gl = RpAge()
                If gl > 0 Then
                    RepTitle ws, r, "Cinsiyet ve yaş"
                    RepChart ws, wsH, r, "genAge", mPNames(g), "", mPNames(gl), "", ""
                End If
            End If
            If d > 0 Then
                RepTitle ws, r, x1 & " kırılımı"
                RepChart ws, wsH, r, "tBar", x1, "", "", "", "count"
                If m > 0 Then
                    RepTitle ws, r, yy & " dağılımı"
                    RepChart ws, wsH, r, "box", x1, "", yy, "", ag
                End If
            End If
        Case "stok"
            If d > 0 And m > 0 Then
                RepTitle ws, r, "ABC analizi"
                RepChart ws, wsH, r, "pareto", x1, "", yy, "", "sum"
                RepTitle ws, r, "Stok dağılımı"
                RepChart ws, wsH, r, "tBar", x1, "", yy, "", "sum"
            End If
            If t > 0 Then
                RepTitle ws, r, "Stok seyri"
                RepChart ws, wsH, r, "tLine", mPNames(t), "", yy, "", ag
            End If
        Case "projerap"
            If d > 0 And SecondDateCol() > 0 Then
                RepTitle ws, r, "Takvim"
                Dim sp As GSpec
                SablonAdd sp, "k2", "gantt", x1, mPNames(t), "", "", "", ""
                sp.X3 = mPNames(SecondDateCol())
                K2Place ws, wsH, sp, ws.Cells(r, 1).Left + 4, ws.Cells(r, 1).Top + 2, 620, 250
                r = r + 19
            End If
            c = RpStatus(d)
            If c > 0 Then
                RepTitle ws, r, "Durum"
                RepChart ws, wsH, r, "spectrum", mPNames(c), "", "", "", "count"
            End If
            If d > 0 Then
                RepTitle ws, r, x1 & " kırılımı"
                RepChart ws, wsH, r, "tBar", x1, "", yy, "", ag
            End If
        Case Else
            If t > 0 Then
                RepTitle ws, r, "Gelişim"
                RepChart ws, wsH, r, "tLine", mPNames(t), "", yy, "", ag
            End If
            If d > 0 Then
                RepTitle ws, r, x1 & " kırılımı"
                RepChart ws, wsH, r, "tBar", x1, "", yy, "", ag
            End If
    End Select
End Sub
