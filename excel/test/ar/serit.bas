
Public Sub RunOz(ByVal outPath As String)
    Open outPath For Output As #1
    On Error GoTo Bad
    Print #1, "XML|" & RibbonXml()
    OtoSetLang "en"
    Print #1, "XMLEN|" & RibbonXml()
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description
    Close #1
End Sub
