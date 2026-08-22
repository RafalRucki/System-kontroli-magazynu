Attribute VB_Name = "Module1"
Sub WyczyscDane()
    Dim lo As ListObject
    Set lo = Worksheets("Przelicznik").ListObjects("Tabela2")
    If lo.AutoFilter.FilterMode Then lo.AutoFilter.ShowAllData
End Sub
' Przycisk 1: "Do zamówienia"
Sub DoZamowienia()
    Dim lo As ListObject
    Set lo = Worksheets("Przelicznik").ListObjects("Tabela2")
    WyczyscDane
    lo.Range.AutoFilter Field:=17, Criteria1:="<=20"   ' kol. Q "na ile dni"
End Sub
' Przycisk 2: "Zamówione pozycje"
Sub ZamowionePozycje()
    Dim lo As ListObject
    Set lo = Worksheets("Przelicznik").ListObjects("Tabela2")
    WyczyscDane
    lo.Range.AutoFilter Field:=18, Criteria1:="<>"     ' kol. R data złożenia zamówienia niepusta
End Sub
' Przycisk 3: "Zła data zamówienia"
Sub ZlaDataZamowienia()
    Dim lo As ListObject
    Set lo = Worksheets("Przelicznik").ListObjects("Tabela2")
    WyczyscDane
    lo.Range.AutoFilter Field:=23, Criteria1:="<0"     ' kol. W < 0 = towar skończy się przed dostawą
End Sub
