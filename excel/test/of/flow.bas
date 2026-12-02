
Private mQ() As String
Private mQN As Long
Private mQI As Long
Private Sub QSet(ByVal s As String)
    Dim p As Variant, i As Long
    p = Split(s, "~")
    mQN = UBound(p) + 1
    ReDim mQ(1 To mQN + 1)
    For i = 1 To mQN
        mQ(i) = p(i - 1)
    Next i
    mQI = 0
End Sub
Private Function QNext() As String
    mQI = mQI + 1
    If mQI > mQN Then Err.Raise 999, , "kuyruk bitti"
    QNext = mQ(mQI)
End Function
Private Function AskCellUI(ByVal prompt As String) As Object
    Dim s As String, k As Long
    s = QNext()
    k = InStr(s, "!")
    Set AskCellUI = ActiveWorkbook.Worksheets(Left$(s, k - 1)).Range(Mid$(s, k + 1))
End Function
Private Function AskTextUI(ByVal prompt As String, ByVal defaultText As String, ByRef answer As String) As Boolean
    answer = QNext()
    AskTextUI = True
End Function
Private Function AskYesUI(ByVal prompt As String) As Boolean
    AskYesUI = (QNext() = "E")
End Function
Private Sub Oops()
    Print #1, "OOPS: " & Err.Number & " " & Err.Description
    Err.Clear
End Sub
Private Sub Go(ByVal cmd As String, ByVal addr As String, ByVal q As String)
    Dim ws As Object
    Set ws = ActiveWorkbook.Worksheets("Satis")
    ws.Activate
    ws.Range(addr).Select
    QSet q
    Print #1, "CMD " & cmd
    Select Case cmd
        Case "Duseyara": F_Duseyara
        Case "Etopla": F_Etopla
        Case "Eğersay": F_Egersay
        Case "EgerOrtalama": F_EgerOrtalama
        Case "Eger": F_Eger
        Case "Toplam": F_Toplam
        Case "Ortalama": F_Ortalama
        Case "Kirp": F_Kirp
        Case "Birlestir": F_Birlestir
        Case "Yil": F_Yil
        Case "Yuvarla": F_Yuvarla
        Case "Pay": F_Pay
        Case "YuzdeDegisim": F_YuzdeDegisim
        Case "Biriken": F_YurumeToplam
        Case "Fark": F_TarihFarki
    End Select
    Dim c As Long, lastC As Long
    lastC = 1
    Do While Len(ws.Cells(1, lastC + 1).Formula) > 0
        lastC = lastC + 1
    Loop
    Print #1, "  col " & lastC & " head=" & ws.Cells(1, lastC).Formula & " f=" & ws.Cells(2, lastC).Formula
End Sub
Public Sub RunOf(ByVal outPath As String)
    Open outPath For Output As #1
    On Error GoTo Bad
    Print #1, "lit " & Lit("12,5") & " | " & Lit("1.234") & " | " & Lit("%20") & " | " & Lit("Ege") & " | " & Lit("a""b") & " | " & Lit("=C2") & " | " & Lit("01.03.2024") & " | " & Lit("00123") & " | " & CriteriaLit(">100") & " | " & CriteriaLit("Ege*") & " | " & ColLetters(28)
    Print #1, "cond " & CondText("$B2", 3, "100") & " | " & CondText("$B2", 7, "x") & " | " & CondText("$B2", 8, "")
    Print #1, "look " & FLookup("$C2", "'Urun'!$A:$C", 3, "") & " | " & FLookup("$C2", "$A:$C", 2, "yok") & " | " & FIndexMatch("$C2", "$B:$B", "$A:$A", "")
    Print #1, "wrap " & WrapIfError("=A1/B1", "=" & """""") & " | " & WrapIfError("=IFERROR(A1,0)", "x")
    Go "Duseyara", "C2", "Urun!A1~Urun!C1~"
    Go "Duseyara", "C2", "Urun!B1~Urun!A1~yok"
    Go "Duseyara", "H2", "Urun!C1~Urun!A1~yok"
    Print #1, "errcount " & CountErrors(ActiveWorkbook.Worksheets("Satis").Range("H2:H31")) & " type " & TypeName(ActiveWorkbook.Worksheets("Satis").Range("H2:H31").Value)
    Go "Etopla", "A2", "E~Satis!E1~Satis!B1~Satis!B2~H"
    Go "Eğersay", "A2", "E~Satis!B1~Satis!B2~H"
    Go "EgerOrtalama", "A2", "E~Satis!E1~Satis!B1~Satis!B2~H"
    Go "Eger", "E2", "3~1000~H~Yuksek~Dusuk~Durum"
    Go "Eger", "E2", "3~1000~E~Satis!B1~1~Ege~1~Evet~Hayir~Iki"
    Go "Kirp", "F2", ""
    Go "Birlestir", "B2", " - ~Satis!C1~H"
    Go "Yil", "A2", ""
    Go "Yuvarla", "E2", "0"
    Go "Pay", "E2", ""
    Go "YuzdeDegisim", "E2", "Satis!D1"
    Go "Biriken", "D2", ""
    Go "Fark", "A2", "Satis!G1~1"
    Go "Toplam", "E2", ""
    Print #1, "done"
    Close #1
    Exit Sub
Bad:
    Print #1, "ERR " & Err.Number & " " & Err.Description
    Close #1
End Sub
