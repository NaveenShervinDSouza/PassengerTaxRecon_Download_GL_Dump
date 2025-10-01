Function Get_Last_Row(ByVal sheetName As String)

Dim LR As Long
'For understanding LR = Last Row

Sheets(sheetName).Activate

Get_Last_Row = ActiveSheet.Cells.Find("*", SearchOrder:=xlByRows, SearchDirection:=xlPrevious).Row

End Function