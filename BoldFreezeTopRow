'Set bold top row and freeze top row
Sub BoldFreezeTop()

    Dim ws As Worksheet
    For Each ws In Worksheets
        ws.Select
        Rows("1:1").Select
        Selection.Font.Bold = True
        Rows("2:2").Select
        ActiveWindow.FreezePanes = True
        Range("A2").Select
    Next

End Sub
