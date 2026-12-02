Public Sub RunOz(ByVal outPath As String)
    Dim found() As String, n As Long, i As Long, q As Variant
    Open outPath For Output As #1
    On Error GoTo Bad
    Dim rx As String
    rx = RibbonXml()
    For Each q In Array("otoGoz", "otoOzet", "otoDil", "otoG0", "otoG4", "otoM1", "otoM5", "otoB1", "otoB40", "otoB200", "otoBd")
        Print #1, "RIB|" & q & "|" & RibbonLabelTr(CStr(q), "") & "|" & LX(RibbonLabelTr(CStr(q), ""))
    Next q
    For Each q In Array("url ayıkla", "barcode", "empty rows", "vlookup", "kolonları satıra çevir", "tek tırnaklı sayılar", "satır satır karşılaştır", "tarih seçici", "şablondan kur", "soldan al")
        n = CommandMatches(CStr(q), found)
        Print #1, "ARA|" & q & "|" & n & "|" & IIf(n > 0, found(1), "")
    Next q
    ActiveWorkbook.Worksheets("Veri").Activate
    ActiveWorkbook.Worksheets("Veri").Range("H2:H3").Select
    QSet ">~<~<~15"
    X_TarihSec
    Print #1, "TARIH|" & Format$(ActiveWorkbook.Worksheets("Veri").Range("H2").Value, "dd.mm.yyyy") & "|" & Format$(ActiveWorkbook.Worksheets("Veri").Range("H3").Value, "dd.mm.yyyy")
    Print #1, "BITTI"
    Close #1
    Exit Sub
Bad:
    Print #1, "HATA|" & Err.Number & "|" & Err.Description & "|" & Erl
    Close #1
End Sub
