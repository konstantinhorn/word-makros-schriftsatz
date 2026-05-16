Sub NaechstenPlatzhalterAnspringen()
    Dim oFind As Find
    Dim oRange As Range

    Set oRange = ActiveDocument.Range( _
        Start:=Selection.Range.End, _
        End:=ActiveDocument.Content.End)

    Set oFind = oRange.Find

    With oFind
        .Text = "[*]"
        .MatchWildcards = False
        .Wrap = wdFindStop

        If .Execute Then
            oRange.Select
        Else
            Set oRange = ActiveDocument.Range( _
                Start:=ActiveDocument.Content.Start, _
                End:=Selection.Range.Start)

            Set oFind = oRange.Find
            .Text = "[*]"

            If .Execute Then
                oRange.Select
                MsgBox "Platzhalter gefunden (Suche vom Anfang).", _
                       vbInformation, "Platzhalter"
            Else
                MsgBox "Kein Platzhalter [*] mehr im Dokument.", _
                       vbInformation, "Platzhalter"
            End If
        End If
    End With
End Sub
