Sub PlatzhalterEinfuegen()
    Dim oRange As Range
    Set oRange = Selection.Range
    oRange.Text = "[*]"
    oRange.HighlightColorIndex = wdYellow
    oRange.Collapse Direction:=wdCollapseEnd
    oRange.Select
    Selection.Range.HighlightColorIndex = wdNoHighlight
End Sub
