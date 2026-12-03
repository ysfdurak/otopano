Attribute VB_Name = "Otoarsiv"
Option Explicit
' Küp arşivi. Kurallar HTML'deki src/arsiv_core.js ile aynıdır; iki tarafın demo çıktısı test/ar/arsiv_esit.py ile karşılaştırılır.
' - Her çekim bir çalıştırmadır: zaman, küp, filtreler, düzen, okunan değer, yeni/değişen/kalkan/geri gelen.
' - Anahtar: küp + düzen + bütün alan=değer çiftleri (filtre alanları dahil). Ölçü başına bir değer.
' - Yeni eklenir; değişmeyene dokunulmaz; değişen güncellenir ve eski/yeni değer günlüğe yazılır.
' - Kaynaktan kalkan silinmez, işaretlenir (kapsam: aynı küp, aynı düzen, bu çekimin filtre değerleri). Geri gelen yeniden aktif olur.
' Depo: SQLite (SQLite3 ODBC sürücüsü), yoksa Access (ACE). İkisi de yoksa demo bellekte çalışır; gerçek arşiv yazılmaz.

' Çekim (normalleştirilmiş)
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
' Kurulan satır
Private arRwN() As String
Private arRwV() As String
Private arRwND As Long
Private arRwM() As String
Private arRwX() As Variant
Private arRwNV As Long
' Okunan kayıtlar (bir küp ve düzen)
Private arfSid() As Long
Private arfRk() As String
Private arfYil() As Variant
Private arfOl() As String
Private arfDg() As Double
Private arfDu() As String
Private arfIlk() As Long
Private arfN As Long
' Çalıştırma kayıtları (bellek deposunda kaydın kendisi, dosyada okunan kopya)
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
' Bağlantı
Private arBk As String
Private arCn As Object
Private arPath As String
Private arErr As String
Private arMemOk As Boolean
Private arBackup As String
' Son çalıştırmanın sonucu
Private arResRun As Long
Private arResSatir As Long
Private arResYeni As Long
Private arResDeg As Long
Private arResKal As Long
Private arResGeri As Long
' Yıl arşivi sonucu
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
' Demo küp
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

' ---------- Ortak yardımcılar ----------
Private Function ArsFS() As String
    ArsFS = ChrW(31)
End Function

Private Function ArsRS() As String
    ArsRS = ChrW(30)
End Function

Private Function ArsNow() As String
    ArsNow = Format$(Now, "yyyy-mm-dd hh:nn:ss")
End Function

' Sözlük: Excel'de Scripting.Dictionary (ikili karşılaştırma); yoksa Collection, anahtar onaltılık yazılır (Collection büyük/küçük harf ayırmaz)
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

' Kararlı birleştirme sıralaması; karşılaştırma kod birimi sırasıyla (JS ve SQLite ile aynı)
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

' Değerden yıl: 1900-2099 arası dört hane, öncesi ve sonrası rakam değil (JS: /(?:^|\D)((?:19|20)\d\d)(?!\d)/)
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

' Satırın yılı: ada göre sıralı alanlardan yıl veren ilki (anahtar zaten sıralı)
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

' ---------- Çekim kurma ----------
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

' Alan adına göre kararlı sıralama (az sayıda alan)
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
    ' Filtre alanları satırın alanlarına eklenir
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

' Access: aynı tablolar; uzun metinler MEMO, karşılaştırılan kup ve duzen TEXT(255)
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

' Sonuç: GetRows dizisi (alan, satır) ya da Empty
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
    If Len(f) = 0 Then f = ArsDocs() & "\Otopano Arşiv"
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

' Yedek: dosyanın o anki hâli Yedek\ altına; en yeni 20 yedek kalır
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

' Arşivi açar: önce yedek, sonra bağlantı. Dosya yoksa SQLite denenir, olmazsa Access kurulur.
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
            arErr = T2("Bu bilgisayarda veritabanı bağlantısı (ADO) yok.", "No database connection (ADO) on this computer.")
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
        ' Yeni arşiv: SQLite sürücüsü varsa SQLite, yoksa Access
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
                arErr = T2("Arşiv için SQLite ODBC sürücüsü ya da Microsoft Access Database Engine gerekli. Kurulum: proje dokümanı, Küp arşivi bölümü.", "The archive needs the SQLite ODBC driver or the Microsoft Access Database Engine. See the project document, Cube archive section.")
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

' LibreOffice Basic ".Open" yazımını dosya açma deyimi sanır: bağlantı CallByName ile açılır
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

' Bir küp ve düzenin kayıtları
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

' ---------- Fark ve yazım (JS: arsDiff + ArsStore.apply) ----------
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
    ' Tür, sonra anahtar sırası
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
            gKay(g) = IIf(fromArc, "Arşiv", "Küp")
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
        If gKay(g) = "Arşiv" Then
            If Not ArsMapHas(yArcM, IIf(IsNull(gYil(g)), "null", CStr(gYil(g)))) Then
                ArsMapSet yArcM, IIf(IsNull(gYil(g)), "null", CStr(gYil(g))), 1
                nArc = nArc + 1
                yArcK(nArc) = IIf(IsNull(gYil(g)), "null", CStr(gYil(g)))
            End If
        End If
    Next i
    ' Yıl tablosu: yıl, sonra kaynak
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

' ---------- Kaynaklar: demo küp ve gerçek PivotTable ----------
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
    ArsDemoRegions = Array("Akdeniz", "Ege", "İç Anadolu", "Marmara")
End Function

Private Function ArsDemoGroups() As Variant
    ArsDemoGroups = Array("Aydınlatma", "Mobilya", "Tekstil")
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
    ardPageG = "(Tümü)"
    ardPageAy = "(Tümü)"
End Sub

Private Sub ArsDemoPull()
    Dim gSel As Variant, gIdx() As Long, nG As Long, months As Variant, i As Long, ri As Long, gi As Long, y As Long, m As Long
    Dim a As Double, c As Double, x As Double, z As Double, agg As Object, kk() As String, ka() As Double, kc() As Double, nk As Long, k As String, reg As Variant, p As Variant, grp As Variant
    gSel = Split(ardPageG, ";")
    grp = ArsDemoGroups()
    If gSel(0) = "(Tümü)" Then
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
    ArsPullBegin "Satış küpü (demo)"
    ArsPullFilter "Ürün grubu", ardPageG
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
            ArsRowDim "Yıl", CStr(p(0))
            ArsRowDim "Ay", CStr(p(1))
            ArsRowDim "Bölge", CStr(p(2))
        Else
            ArsRowDim "Bölge", CStr(p(0))
        End If
        ArsRowVal "Adet", ka(i)
        ArsRowVal "Ciro", kc(i)
        ArsRowEnd
    Next i
    ArsPullEnd
End Sub

' Rapor filtresinin seçili değeri: başlık (caption) olarak; yoksa teknik ad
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
    If Len(s) = 0 Or InStr(1, s, "[All]", vbTextCompare) > 0 Or KupIsAll(s) Or LCase$(s) = "all" Then s = "(Tümü)"
    ArsPageText = s
End Function

' Gerçek küp: değer hücreleri tek tek okunur (alt toplam ve genel toplam alınmaz)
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
            Application.StatusBar = T2("Arşiv: ", "Archive: ") & n & " / " & tot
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
        If Len(ArsSrcGetPage) = 0 Or InStr(1, ArsSrcGetPage, "[All]", vbTextCompare) > 0 Then ArsSrcGetPage = "Tümü"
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

' ---------- Yılı arşivle (JS: arsYearArchive) ----------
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
        aryErr = T2("Bu yıla ait ay bulunamadı.", "No months found for this year.")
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
        Case 1: ArsStepName = T2("Küp bugün: 2024, 2025, 2026", "The cube today: 2024, 2025, 2026")
        Case 2: ArsStepName = T2("Ay sonu düzeltmesi: iki bölgede adet değişti", "Month-end correction: units changed in two regions")
        Case 3: ArsStepName = T2("Yıl kapanmadan 2024 ay ay arşivlenir", "Before year-end, 2024 is archived month by month")
        Case 4: ArsStepName = T2("Yılbaşı: küp 2024'ü sildi, Ocak 2027 geldi", "New year: the cube dropped 2024, January 2027 arrived")
        Case 5: ArsStepName = T2("Rapor: 2024 arşivden geri gelir", "Report: 2024 comes back from the archive")
    End Select
End Function

Private Function ArsStepTime(ByVal i As Long) As String
    ArsStepTime = Choose(i, "2026-12-01 09:00:00", "2026-12-31 18:00:00", "2026-12-31 18:30:00", "2027-01-02 09:00:00", "2027-01-02 09:05:00")
End Function

Private Function ArsRunLine() As String
    ArsRunLine = T2(Format$(arResSatir, "#,##0") & " değer okundu: " & arResYeni & " yeni, " & arResDeg & " değişen, " & arResKal & " kaynaktan kalkan, " & arResGeri & " geri gelen.", _
        Format$(arResSatir, "#,##0") & " values read: " & arResYeni & " new, " & arResDeg & " changed, " & arResKal & " removed at source, " & arResGeri & " returned.")
End Function

Private Sub ArsTraceRun(ByVal stepId As Long)
    ArsTr "ADIM|" & stepId & "|" & arResRun & "|" & arResSatir & "|" & arResYeni & "|" & arResDeg & "|" & arResKal & "|" & arResGeri & "|" & arFtext
End Sub

' Demo: adımları sırayla çalıştırır; ws verilirse sonucu sayfaya yazar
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
                ws.Cells(r, 1).Value = "'" & T2("Önce arşivin yedeği alındı (" & arDemoBk & ". yedek)" & IIf(arBk = "mem", "", ": " & arBackup) & ".", "The archive was backed up first (backup " & arDemoBk & ")" & IIf(arBk = "mem", "", ": " & arBackup) & ".")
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
                        ws.Cells(r, 1).Value = "'" & T2(arResKal & " değer küpten kalktı: silinmedi, ""kaynakta yok"" diye işaretlendi.", arResKal & " values left the cube: not deleted, flagged as ""not in source"".")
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
                ArsReport "Satış küpü (demo)"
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

' Eşitlik testi için: günlük ve özet (yalnız bellek deposu)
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

' ---------- Sayfaya yazım ----------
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
    HeaderRowAt ws, r, 1, Array(T2("Kayıt", "Record"), T2("Ölçü", "Measure"), T2("Eski", "Old"), T2("Yeni", "New"))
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
    ws.Cells(r, 1).Value = "'" & T2(yr & ": " & aryN & " ay tek tek çekildi ve arşive yazıldı. Ayların toplamı yılın toplamıyla " & IIf(aryOk, "tutuyor.", "TUTMUYOR."), _
        yr & ": " & aryN & " months pulled one by one and archived. Monthly totals " & IIf(aryOk, "match", "DO NOT match") & " the year total.")
    r = r + 1
    HeaderRowAt ws, r, 1, Array(T2("Ölçü", "Measure"), T2("Ayların toplamı", "Sum of months"), T2("Yıl toplamı", "Year total"), T2("Fark", "Difference"), T2("Durum", "Status"))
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

' Rapor: yıllar tablosu + satırlar (limit > 0 ise arşivden gelenler önde, ilk limit satır)
Private Function ArsWriteReport(ByVal ws As Object, ByVal r As Long, ByVal limit As Long) As Long
    Dim i As Long, j As Long, c As Long, hdr() As Variant, ord() As Long, n As Long, k As Long, data() As Variant, r0 As Long
    ws.Cells(r, 1).Value = "'" & T2("Küpteki yıllar: " & IIf(Len(arpLive) > 0, Replace(arpLive, ",", ", "), "-") & ". Yalnız arşivde kalan yıllar: " & IIf(Len(arpArc) > 0, Replace(arpArc, ",", ", "), "yok") & ". " & Format$(arpN, "#,##0") & " satır.", _
        "Years in the cube: " & IIf(Len(arpLive) > 0, Replace(arpLive, ",", ", "), "-") & ". Years only in the archive: " & IIf(Len(arpArc) > 0, Replace(arpArc, ",", ", "), "none") & ". " & Format$(arpN, "#,##0") & " rows.")
    r = r + 2
    ws.Cells(r, 1).Value = "'" & T2("Yıllara göre", "By year")
    ws.Cells(r, 1).Font.Bold = True
    r = r + 1
    ReDim hdr(0 To 2 + arpNM)
    hdr(0) = T2("Yıl", "Year")
    hdr(1) = T2("Kaynak", "Source")
    hdr(2) = T2("Satır", "Rows")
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
    ws.Cells(r, 1).Value = "'" & T2("Satırlar", "Rows") & IIf(limit > 0 And arpN > limit, T2(" (ilk " & limit & ", arşivden gelenler önde)", " (first " & limit & ", archived first)"), "")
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
    hdr(arpNF + arpNM + 1) = T2("Arşive giriş", "Archived on")
    HeaderRowAt ws, r, 1, hdr
    r0 = r
    ' Sıra: arşivden gelenler, sonra küpten gelenler
    ReDim ord(1 To arpN + 1)
    For i = 1 To arpN
        If arpKay(i) = "Arşiv" Then
            n = n + 1
            ord(n) = i
        End If
    Next i
    If limit = 0 Then n = 0
    For i = 1 To arpN
        If limit = 0 Or arpKay(i) <> "Arşiv" Then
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
        ' Alan değerleri metin kalır (2024 sayıya, 2024-01 tarihe dönmesin)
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

' Sayı biçimi: tam sayılar "#,##0", kesirliler "#,##0.##" (sondaki ayırıcı görünmesin)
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

' Sütun genişlikleri: A uzun cümleler için sabit, diğerleri içeriğe göre (en çok 40)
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
    If k = "Arşiv" Then ArsKayTxt = T2("Arşiv", "Archive") Else ArsKayTxt = T2("Küp", "Cube")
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
' Küp paneli "Uygula ve güncelle" sonrası: paneldeki küplere bağlı her PivotTable arşive yazılır (önce tek yedek)
Private Function ArsAfterApply(ByVal wb As Object, ByVal conns As String) As String
    Dim sh As Object, pt As Object, n As Long, tS As Long, tY As Long, tD As Long, tK As Long, tG As Long, opened As Boolean
    On Error GoTo Fail
    For Each sh In wb.Worksheets
        For Each pt In sh.PivotTables
            If KupIsOlap(pt) Then
                If InStr(vbLf & conns, vbLf & KupConn(pt) & vbLf) > 0 Then
                    If Not opened Then
                        If Not ArsOpen(ArsFolder(), False) Then
                            ArsAfterApply = T2("Arşive yazılamadı: ", "Could not archive: ") & arErr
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
    ArsAfterApply = T2("Arşiv: " & n & " PivotTable yazıldı. " & Format$(tS, "#,##0") & " değer: " & tY & " yeni, " & tD & " değişen, " & tK & " kaynaktan kalkan, " & tG & " geri gelen.", _
        "Archive: " & n & " PivotTables written. " & Format$(tS, "#,##0") & " values: " & tY & " new, " & tD & " changed, " & tK & " removed at source, " & tG & " returned.") & _
        IIf(Len(arBackup) > 0, " " & T2("Önce yedek alındı: ", "Backed up first: ") & arBackup, "")
    Exit Function
Fail:
    ArsAfterApply = T2("Arşive yazılamadı: ", "Could not archive: ") & Err.Description
    Err.Clear
    ArsClose
    Application.StatusBar = False
End Function

' Panelde seçili satırın PivotTable'ı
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
        Say T2("Küp filtre panelinde ay alanının satırını seç, sonra Yılı arşivle'ye bas.", "On the cube filter panel, select the month field's row, then press Archive a year.")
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
        Say T2("Bu alanın değerlerinde yıl bulunamadı. Ay alanını seç (ör. 2024-01, Ocak 2024).", "No year found in this field's values. Select the month field (e.g. 2024-01, January 2024).")
        Exit Sub
    End If
    Application.ScreenUpdating = True
    If Not AskTextUI(T2("Hangi yıl ay ay arşivlensin? Bu alandaki yıllar: ", "Which year should be archived month by month? Years in this field: ") & Replace(ys, ",", ", "), CStr(minY), ans) Then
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
        Say T2("Arşiv açılamadı: ", "Could not open the archive: ") & arErr
        Exit Sub
    End If
    ArsYearArchive tech, yr
    ArsClose
    ArsRestoreField cf, oldOr, oldPos
    Set ws = ArsSheet(Application.ActiveWorkbook, T2("Arşiv yılı", "Archive year"))
    ArsSheetTitle ws, T2("Yılı arşivle: ", "Archive a year: ") & yr, conn & IIf(Len(arBackup) > 0, " · " & T2("Önce yedek alındı: ", "Backed up first: ") & arBackup, "")
    r = ArsWriteYear(ws, 3, yr)
    r = r + 2
    HeaderRowAt ws, r, 1, Array(T2("Ay", "Month"), T2("Çalıştırma", "Run"), T2("Okunan", "Read"), T2("Yeni", "New"), T2("Değişen", "Changed"), T2("Kalkan", "Removed"))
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

' Okuma işleri (rapor, analiz) arşiv yoksa dosya kurmaz ve yedek almaz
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
            Say T2("Arşiv açılamadı: ", "Could not open the archive: ") & arErr
        Else
            Say T2("Arşivde henüz çekim yok. Küp panelinde Uygula ve güncelle'ye bastığında arşiv kendiliğinden dolar.", "The archive has no pulls yet. It fills itself when you press Apply and update on the cube panel.")
        End If
        Exit Sub
    End If
    If Len(conn) > 0 Then kup = conn Else kup = ArsLastCube()
    If Len(kup) = 0 Or Not ArsReport(kup) Then
        ArsClose
        Say T2("Arşivde henüz çekim yok. Küp panelinde Uygula ve güncelle'ye bastığında arşiv kendiliğinden dolar.", "The archive has no pulls yet. It fills itself when you press Apply and update on the cube panel.")
        Exit Sub
    End If
    ArsClose
    Application.ScreenUpdating = False
    Set ws = ArsSheet(Application.ActiveWorkbook, T2("Arşiv raporu", "Archive report"))
    ArsSheetTitle ws, T2("Arşiv raporu: ", "Archive report: ") & kup, T2("Küpteki yıllar ile yalnız arşivde kalan eski yıllar birlikte. Kaynak sütunu satırın nereden geldiğini söyler.", "Years in the cube together with older years kept only in the archive. The Source column tells where each row comes from.")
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

' Analizler (SQLite: CTE ve pencere fonksiyonları). Sorgular HTML'dekiyle aynı metin.
Private Function ArsQuerySql(ByVal i As Long) As String
    Dim L As String
    L = vbLf
    Select Case i
        Case 1
            ArsQuerySql = "WITH son AS (" & L & "  SELECT a.yil, s.olcu, s.deger," & L & "         CASE s.durum WHEN 'aktif' THEN 'Küp' ELSE 'Arşiv' END AS kaynak" & L & "  FROM arsiv_satir s JOIN arsiv_anahtar a ON a.sid = s.sid" & L & "  WHERE a.kup = :kup AND a.duzen = :duzen" & L & ")" & L & _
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
    ArsQueryName = Choose(i, T2("Yıl ve kaynağa göre toplam (CTE)", "Totals by year and source (CTE)"), T2("Dönemden döneme değişim (LAG)", "Period-over-period change (LAG)"), _
        T2("Yıl içi kümülatif (SUM OVER)", "Year-to-date running total (SUM OVER)"), T2("Çalıştırma günlüğü", "Run log"), T2("Değer değişiklikleri (eski → yeni)", "Value changes (old → new)"))
End Function

' Dönem alanı: düzendeki alanlardan bütün değerleri yıl veren ilki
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
            Say T2("Arşiv açılamadı: ", "Could not open the archive: ") & arErr
        Else
            Say T2("Arşivde henüz çekim yok.", "The archive has no pulls yet.")
        End If
        Exit Sub
    End If
    If arBk <> "sqlite" Then
        ArsClose
        Say T2("Analiz sorguları (CTE ve pencere fonksiyonları) SQLite arşivinde çalışır. Bu arşiv Access'te: SQLite ODBC sürücüsünü kurup arşivi yeniden başlatabilir ya da HTML sürümünde arşiv dosyasını açabilirsin.", "The analysis queries (CTEs and window functions) need a SQLite archive. This archive is in Access: install the SQLite ODBC driver, or open the archive file in the HTML version.")
        Exit Sub
    End If
    kup = ArsLastCube()
    If Len(kup) = 0 Then
        ArsClose
        Say T2("Arşivde henüz çekim yok.", "The archive has no pulls yet.")
        Exit Sub
    End If
    lay = ArsMainLayout(kup)
    alan = ArsPeriodField(kup, lay)
    Application.ScreenUpdating = False
    Set ws = ArsSheet(Application.ActiveWorkbook, T2("Arşiv analizleri", "Archive analyses"))
    ArsSheetTitle ws, T2("Arşiv analizleri: ", "Archive analyses: ") & kup, T2("SQLite sorguları: CTE (WITH), LAG, SUM OVER, RANK. Sorgu metni her başlığın altında.", "SQLite queries: CTE (WITH), LAG, SUM OVER, RANK. The query text is under each title.")
    r = 3
    For q = 1 To 5
        sql = ArsQuerySql(q)
        ' :ad parametreleri sırayla ? olur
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
                        ' SQLite ODBC hesaplanan sütunları metin döndürür: sayı gibi duranı sayı yaz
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
        kind = T2("henüz yok (ilk çekimde kurulur)", "not created yet (created on the first pull)")
    End If
    If Not AskTextUI(T2("Arşiv klasörü. Arşiv: ", "Archive folder. Archive: ") & kind & T2(". Yedekler bu klasörün Yedek alt klasöründe (son 20). Değiştirmek için yeni klasörü yaz:", ". Backups are in its Yedek subfolder (last 20). To change it, type a new folder:"), f, ans) Then Exit Sub
    ans = Trim$(ans)
    If Right$(ans, 1) = "\" Then ans = Left$(ans, Len(ans) - 1)
    If Len(ans) = 0 Or ans = f Then Exit Sub
    OzRegSet "ArsivKlasor", ans
    Say T2("Arşiv klasörü: ", "Archive folder: ") & ans & T2(". Eski klasördeki arşiv taşınmadı; istersen dosyayı kendin taşı.", ". The archive in the old folder was not moved; move the file yourself if you want.")
End Sub

' Demo: 3 yıllık sentetik küp; arşiv ayrı bir demo dosyasında (gerçek arşive dokunmaz)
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
    Set ws = ArsSheet(Application.ActiveWorkbook, T2("Arşiv demosu", "Archive demo"))
    ArsSheetTitle ws, T2("Küp arşivi demosu: 3 yıllık sentetik küp", "Cube archive demo: 3-year synthetic cube"), T2("Kurgusal satış küpü: 2024-2026, 4 bölge, 3 ürün grubu. Şirket verisi yok.", "A fictional sales cube: 2024-2026, 4 regions, 3 product groups. No company data.")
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

' Demo adımları: dosya deposunda her yazan adımdan önce kapatılır, yedeklenir, yeniden açılır
Private Sub ArsDemoRun(ByVal ws As Object, ByRef r As Long, ByVal folder As String)
    arDemoDir = folder
    arSkipBk = False
    If Not ArsOpen(folder, True) Then Err.Raise 1004, , arErr
    ArsDemoSteps ws, r
    ArsClose
    If arBk = "mem" And Not ws Is Nothing And Not arMemOk Then
        r = r + 2
        ws.Cells(r, 1).Value = "'" & T2("Bu bilgisayarda SQLite ODBC sürücüsü ya da Access motoru bulunamadı; demo bellekte çalıştı. Gerçek arşiv için proje dokümanındaki kurulum adımlarına bak.", "No SQLite ODBC driver or Access engine on this computer; the demo ran in memory. See the project document for the setup steps.")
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
