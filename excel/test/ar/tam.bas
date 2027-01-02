
' Karışan etiketler: özet ve panolar kurulur, süzgeçten her etiket tek tek seçilir; sonuçları uslu_kod.py bağımsız hesapla karşılaştırır
' Yardımcı tabloların ve özetin hata sayısı, pareto tablosunun her etiketi ve değeri
Private Sub Durum(ByVal ad As String, ByVal wv As Object, ByVal wsH As Object, ByVal ws As Object)
    Dim c As Object, n As Long, r As Long, s As String
    wv.Calculate
    wsH.Calculate
    ws.Calculate
    For Each c In wsH.UsedRange.Cells
        If Left$(CStr(c.Formula), 1) = "=" Then If c.Text Like "[#]*" Or c.Text Like "Err*" Then n = n + 1
    Next c
    For r = 58 To 97
        If ws.Cells(r, 4).Text Like "[#]*" Or ws.Cells(r, 4).Text Like "Err*" Then n = n + 1
    Next r
    For r = 4 To 23
        s = s & "|" & wsH.Cells(r, 8).Value & "=" & wsH.Cells(r, 9).Value
    Next r
    Print #1, "DURUM|" & ad & "|" & n & s
End Sub

' Son kurulan yardımcı tablonun satırları: etiket ve değerler
Private Sub Tablo(ByVal wsH As Object, ByVal ad As String)
    Dim r As Long, c As Long, s As String
    wsH.Calculate
    For r = 4 To 3 + mKN
        s = ""
        For c = mKB To mKB + 4
            s = s & "|" & wsH.Cells(r, c).Value
        Next c
        Print #1, "TAB|" & ad & s
    Next r
End Sub

Public Sub RunOz(ByVal outPath As String)
    Dim ws As Object, wv As Object, wsH As Object, sp As GSpec, ids As Variant, p As Variant, i As Long, n As Long
    Open outPath For Output As #1
    Dim t0 As Double
    t0 = Timer
    On Error GoTo Bad
    K2TestMode True
    Set wv = ActiveWorkbook.Worksheets("Veri")
    wv.Activate
    wv.Range("A2").Select
    QSet "1"
    X_YoneticiOzeti
    Set ws = ActiveWorkbook.Worksheets("Yönetici özeti")
    Print #1, "KURULUM|sn|" & Round(Timer - t0, 1) & "|" & mTamN
    Print #1, "NOT|" & ws.Range("B2").Value
    Print #1, "ROL|" & ws.Range("B2").Value
    n = 5
    Do While Len("" & ws.Cells(n + 1, 30).Value) > 0
        n = n + 1
        If "" & ws.Range("K5").Value = "Raf" Then
            If ws.Range("L5").NumberFormat = "@" Then ws.Range("L5").Value = "'" & ws.Cells(n, 30).Value Else ws.Range("L5").Value = ws.Cells(n, 30).Value
            ws.Calculate
            Print #1, "SUZ|" & ws.Cells(n, 30).Value & "|" & ws.Range("AB5").Value & "|" & ws.Range("AB6").Value
        End If
    Loop
    ws.Range("L5").Value = OzAll()
    ws.Calculate
    wv.Activate
    wv.Range("A2").Select
    If Not ProfileActive() Then Print #1, "PROFIL YOK"
    Set wsH = CalcSheet(ActiveWorkbook)
    ids = Array("lollipop;Raf;;Tutar;;sum", "pareto;Raf;;Tutar;;sum", "slope;Raf;Ay;Tutar;;sum", "sunburst;Raf;Kategori;Tutar;;sum", "bubble;Raf;;Tutar;Tutar;mean", "tBar;Raf;;;;count")
    For i = 0 To UBound(ids)
        p = Split(ids(i), ";")
        ResetSpec sp
        sp.Kind = "k2"
        sp.K = p(0)
        sp.X = p(1)
        sp.X2 = p(2)
        sp.Y = p(3)
        sp.Y2 = p(4)
        sp.Agg = p(5)
        K2Helper wsH, sp
        If mKC = 0 And mKN = 0 Then K2Helper2 wsH, sp
        K2Tam wsH
        Print #1, "PANO|" & sp.K & "|" & mKN & "|" & mKB
        Tablo wsH, sp.K
    Next i
    ' Aynı pano bir daha: etiketler bellekteyken de çağrı bir kez sayılır (yavaşlık eşiği buna bakar)
    n = mTamCan
    K2Helper wsH, sp
    If mKC = 0 And mKN = 0 Then K2Helper2 wsH, sp
    K2Tam wsH
    Print #1, "ESIK|" & n & "|" & mTamCan
    Print #1, "CEVRILEN|" & mTamN & "|sn|" & Round(Timer - t0, 1)
    ' Kaynakta satır ekleme, silme, sıralama, araya sütun ekleme: formüllerin hiçbiri hataya düşmez, toplamlar kaynakla aynı kalır
    Durum "ilk", wv, wsH, ws
    If Len(Environ("OZYAPI")) = 0 Then
        Print #1, "BITTI"
        Close #1
        Exit Sub
    End If
    wv.Rows(10).Insert
    Durum "satir ekle", wv, wsH, ws
    ' Kurulumda yalnız yazı olan kodun sayı hücresi sonradan yazılır
    If Len(Environ("OZYAZ")) > 0 Then
        wv.Range("A10").Value = wv.Range("A9").Value
        wv.Range("B10").Value = CDbl(Environ("OZYAZ"))
        wv.Range("C10").Value = "Yeni"
        wv.Range("D10").Value = 1000000
        Durum "sayi yaz", wv, wsH, ws
        Print #1, "BITTI"
        Close #1
        Exit Sub
    End If
    wv.Rows(10).Delete
    wv.Rows(12).Delete
    Durum "satir sil", wv, wsH, ws
    wv.Range("A2:D" & mPLast - 1).Sort Key1:=wv.Range("D2"), Order1:=2, Header:=2
    Durum "sirala", wv, wsH, ws
    wv.Columns(2).Insert
    wv.Range("B1").Value = "Not"
    wv.Range("B2:B" & mPLast).Value = "x"
    Durum "sutun ekle", wv, wsH, ws
    ' Sütunlar kaydıktan sonra kurulan ikinci pano
    wv.Activate
    wv.Range("A2").Select
    If Not ProfileActive() Then Print #1, "PROFIL YOK"
    ResetSpec sp
    sp.Kind = "k2"
    sp.K = "lollipop"
    sp.X = "Raf"
    sp.Y = "Tutar"
    sp.Agg = "sum"
    K2Helper wsH, sp
    If mKC = 0 And mKN = 0 Then K2Helper2 wsH, sp
    K2Tam wsH
    Tablo wsH, "ikinci"
    Durum "ikinci pano", wv, wsH, ws
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & i
    Close #1
End Sub
