Attribute VB_Name = "Otodil"
' ---------- Dil: Türkçe / İngilizce ----------
' Varsayılan: OTOPANO_LANG ortam değişkeni (tr/en), yoksa kayıtlı seçim, yoksa Office arayüz dili (Türkçe değilse İngilizce).
' Metinler kaynakta Türkçe durur; İngilizcede LX sözlükten karşılığını verir. Karşılığı olmayan metin olduğu gibi kalır.

Private mLang As Long
Private mLx As Collection
Private mRib As Object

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

' Sınama ve elle seçim için: "tr" veya "en"
Public Sub OtoSetLang(ByVal l As String)
    If LCase$(l) = "en" Then mLang = 2 Else mLang = 1
End Sub

Public Sub LxNew()
    Set mLx = New Collection
End Sub

' Koleksiyon anahtarları büyük/küçük harf ayırmaz: aynı anahtarda ~ eklenerek ayrılır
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

' İki dilli kısa metin: kaynakta yerinde yazılır
' Tarih hücrelerinin biçimi: İngilizcede ay adıyla, "02.03.2026" 2 Mart mı 3 Şubat mı diye okunmasın
Public Function OtoDF() As String
    OtoDF = T2("dd.mm.yyyy", "[$-409]d mmm yyyy")
End Function

' Ay basliklari (mmm yy). Ingilizcede ay adi Windows dilinden bagimsiz Ingilizce: [$-409]
Public Function OtoAyF(ByVal f As String) As String
    OtoAyF = T2(f, "[$-409]" & f)
End Function

' Bugunun tarihi, metin olarak (Format$ ay adini Windows dilinde yazar)
Public Function OtoBugun() As String
    OtoBugun = T2(Format$(Date, "dd.mm.yyyy"), Day(Date) & " " & Split("Jan Feb Mar Apr May Jun Jul Aug Sep Oct Nov Dec", " ")(Month(Date) - 1) & " " & Year(Date))
End Function


Public Function T2(ByVal tr As String, ByVal en As String) As String
    If OtoEN() Then T2 = en Else T2 = tr
End Function

' Komut listesindeki "Kod|Etiket" İngilizcede "Kod|English|Türkçe" olur; arama iki dilde de bulur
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
        LxMonths = Array("Ocak", "Şubat", "Mart", "Nisan", "Mayıs", "Haziran", "Temmuz", "Ağustos", "Eylül", "Ekim", "Kasım", "Aralık")
    End If
End Function

' ---------- Şerit ----------

Public Sub RibbonOnLoad(ribbon As Object)
    Set mRib = ribbon
End Sub

' Etiket Türkçe olarak tag içinde durur (düğmelerde tag komut kodudur, etiket katalogdan bulunur)
Public Sub RibbonLabel(control As Object, ByRef returnedVal)
    returnedVal = LX(RibbonLabelTr(CStr(control.ID), CStr(control.Tag)))
End Sub

Public Sub X_Dil()
    Dim msg As String
    If OtoEN() Then
        OtoSetLang "tr"
        msg = "Dil Türkçe oldu. Şerit etiketleri hemen, açık menüler Excel yeniden açılınca değişir."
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
