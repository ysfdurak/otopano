
Private mQA() As String
Private mQAN As Long
Private mQAI As Long
Private mScenDir As String
Private Sub QSet(ByVal s As String)
    Dim p As Variant, i As Long
    p = Split(s, "~")
    mQAN = UBound(p) + 1
    ReDim mQA(1 To mQAN + 1)
    For i = 1 To mQAN
        mQA(i) = p(i - 1)
    Next i
    mQAI = 0
End Sub
Private Function QNext() As String
    mQAI = mQAI + 1
    If mQAI > mQAN Then Err.Raise 999, , "kuyruk bitti"
    QNext = mQA(mQAI)
End Function
Private Function AskCellUI(ByVal prompt As String) As Object
    Dim s As String, k As Long
    s = QNext()
    Print #1, "PICK " & s & " <- " & Left$(prompt, 60)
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
Private Function AskThree(ByVal prompt As String) As Long
    Print #1, "ASK3 " & Left$(Replace(prompt, vbCrLf, " / "), 120)
    AskThree = CLng(QNext())
End Function
Private Function ExcelFinds(ByRef it As MisItem, ByVal listRng As Object) As Boolean
    ExcelFinds = False
End Function
Private Sub Oops()
    Print #1, "OOPS: " & Err.Number & " " & Err.Description
    Err.Clear
End Sub
Private Function ScenarioFolder() As String
    ScenarioFolder = mScenDir
End Function
Private Sub RunCommand(ByVal cmd As String)
    Print #1, "  run " & cmd
    Select Case cmd
        Case "F_Duseyara": F_Duseyara
        Case "F_Eger": F_Eger
        Case "F_Yuvarla": F_Yuvarla
        Case "F_YurumeToplam": F_YurumeToplam
        Case "F_Pay": F_Pay
        Case "F_Etopla": F_Etopla
        Case "F_Birlestir": F_Birlestir
        Case "F_Toplam": F_Toplam
        Case "F_Yil": F_Yil
        Case "F_EslesmeKontrol": F_EslesmeKontrol
        Case Else: Print #1, "BILINMEYEN " & cmd
    End Select
End Sub
Private Sub Go(ByVal cmd As String, ByVal addr As String, ByVal q As String)
    Dim ws As Object
    Set ws = ActiveWorkbook.Worksheets("Satis")
    ws.Activate
    ws.Range(addr).Select
    QSet q
    RunCommand cmd
End Sub
Public Sub RunScen(ByVal outPath As String, ByVal dirPath As String, ByVal scenFile As String)
    Dim i As Long
    mScenDir = dirPath
    Open outPath For Output As #1
    On Error GoTo Bad
    Dim tf As Integer, tl As String, ta(1 To 5) As String, tb() As String
    tf = FreeFile
    Open dirPath & "../m.txt" For Input As #tf
    Line Input #tf, tl
    Print #1, "LINETEST [" & tl & "]"
    ta(1) = tl
    ReDim tb(1 To 3)
    tb(1) = tl
    Print #1, "LINETEST2 [" & ta(1) & "][" & tb(1) & "]"
    Close #tf
    Print #1, "ref " & IsSimpleRef("C2") & IsSimpleRef("$C$2") & IsSimpleRef("WEBSERVICE(1)") & IsSimpleRef("A1B2")
    Go "F_Duseyara", "C2", "Urun!A1~Urun!C1~~3"
    Go "F_Eger", "E2", "3~1000~H~Yuksek~Dusuk~Durum"
    Go "F_Yil", "A2", ""
    mOutMode = "sheet"
    Go "F_Yuvarla", "E2", "0"
    Go "F_YurumeToplam", "D2", ""
    Go "F_Pay", "E2", ""
    Go "F_Etopla", "A2", "E~Satis!E1~Satis!B1~Satis!B2~H"
    Go "F_Birlestir", "B2", " / ~Satis hesap!B1~H"
    mOutMode = "right"
    Go "F_Toplam", "E2", ""
    Print #1, "kayit adim " & StepCount()
    For i = 1 To mLogN
        Print #1, "LOG " & Replace(mLog(i), vbTab, " | ")
    Next i
    QSet "Aylik"
    S_SenaryoKaydet
    Print #1, "sonra " & StepCount()
    Dim w As Object
    Set w = ActiveWorkbook.Worksheets("Yeni")
    w.Activate
    w.Range("B2").Select
    QSet "Yeni!E1"
    RunScenarioFile scenFile
    Print #1, "done"
    Close #1
    Exit Sub
Bad:
    Print #1, "ERR " & Err.Number & " " & Err.Description
    Close #1
End Sub
