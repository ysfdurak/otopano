
Public Sub RunOz(ByVal outPath As String)
    Open outPath For Output As #1
    On Error GoTo Bad
    Print #1, "XML|" & RibbonXml()
    OtoSetLang "en"
    Print #1, "XMLEN|" & RibbonXml()
    Dim ids As Variant, i As Long
    ' Test kopyasında çeviri sözlüğü yok: bir eşleme elle eklenir, derlemenin LX("Pano") sarmasını taklit eder
    LxNew
    LxAdd "Pano", "Dashboard"
    Print #1, "XMLEN2|" & RibbonXml()
    ids = Array("otoG0")
    For i = 0 To UBound(ids)
        Print #1, "ETIKET|en|" & ids(i) & "|" & RibbonLabelTr(CStr(ids(i)), "") & "|" & LX(RibbonLabelTr(CStr(ids(i)), ""))
    Next i
    OtoSetLang "tr"
    For i = 0 To UBound(ids)
        Print #1, "ETIKET|tr|" & ids(i) & "|" & LX(RibbonLabelTr(CStr(ids(i)), ""))
    Next i
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description
    Close #1
End Sub
