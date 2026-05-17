' =============================================================
' SchriftsatzTools.bas
' Alle Makros in einer Datei – einfach in Word importieren.
' VBA-Editor: Alt+F11 → Datei → Datei importieren
' =============================================================

Sub PlatzhalterEinfuegen()
    Dim oRange As Range
    Set oRange = Selection.Range
    oRange.Text = "[*]"
    oRange.HighlightColorIndex = wdYellow
    oRange.Collapse Direction:=wdCollapseEnd
    oRange.Select
    Selection.Range.HighlightColorIndex = wdNoHighlight
End Sub
' -------------------------------------------------------------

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

' -------------------------------------------------------------

Sub GeschuetzteLeerzeichenEinfuegen()

    Dim NBSP As String
    NBSP = Chr(160)

    If MsgBox("Geschützte Leerzeichen im gesamten Dokument einfügen?" & vbCrLf & vbCrLf & _
              "Erfasste Kürzel: §/§§, Abs., S., Hs., Nr., lit., Alt., Var., " & _
              "Rn., Bl., Art., Ziff., Kap." & vbCrLf & vbCrLf & _
              "Bereits gesetzte geschützte Leerzeichen bleiben unverändert.", _
              vbYesNo + vbQuestion, "Geschützte Leerzeichen") = vbNo Then
        Exit Sub
    End If

    Dim patterns(12)     As String
    Dim replacements(12) As String

    patterns(0) = "§ ([0-9])"
    replacements(0) = "§" & NBSP & "\1"

    patterns(1) = "Abs. ([0-9])"
    replacements(1) = "Abs." & NBSP & "\1"

    patterns(2) = "Nr. ([0-9])"
    replacements(2) = "Nr." & NBSP & "\1"

    patterns(3) = "Art. ([0-9])"
    replacements(3) = "Art." & NBSP & "\1"

    patterns(4) = "Rn. ([0-9])"
    replacements(4) = "Rn." & NBSP & "\1"

    patterns(5) = "S. ([0-9])"
    replacements(5) = "S." & NBSP & "\1"

    patterns(6) = "Hs. ([0-9])"
    replacements(6) = "Hs." & NBSP & "\1"

    patterns(7) = "lit. ([a-z])"
    replacements(7) = "lit." & NBSP & "\1"

    patterns(8) = "Alt. ([0-9])"
    replacements(8) = "Alt." & NBSP & "\1"

    patterns(9) = "Var. ([0-9])"
    replacements(9) = "Var." & NBSP & "\1"

    patterns(10) = "Bl. ([0-9])"
    replacements(10) = "Bl." & NBSP & "\1"

    patterns(11) = "Ziff. ([0-9])"
    replacements(11) = "Ziff." & NBSP & "\1"

    patterns(12) = "Kap. ([0-9])"
    replacements(12) = "Kap." & NBSP & "\1"

    Dim i        As Integer
    Dim oContent As Range

    For i = 0 To UBound(patterns)
        Set oContent = ActiveDocument.Content
        With oContent.Find
            .ClearFormatting
            .Replacement.ClearFormatting
            .Text             = patterns(i)
            .Replacement.Text = replacements(i)
            .MatchWildcards   = True
            .MatchCase        = True
            .Forward          = True
            .Wrap             = wdFindContinue
            .Format           = False
            .Execute Replace:=wdReplaceAll
        End With
    Next i

    MsgBox "Fertig! Geschützte Leerzeichen wurden gesetzt.", _
           vbInformation, "Geschützte Leerzeichen"

End Sub
