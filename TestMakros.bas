' VBA Test Makro - Excel Module
' Fügt in Excel ein: Alt+F11 -> Einfügen -> Modul -> Code einfügen

Sub LeereZeilenLoeschen()
    Dim bereich As Range
    Dim i As Long
    Dim geloescht As Long
    
    Set bereich = Selection
    geloescht = 0
    
    ' Von unten nach oben löschen (sonst verschieben sich Indices)
    For i = bereich.Rows.Count To 1 Step -1
        If Application.WorksheetFunction.CountA(bereich.Rows(i)) = 0 Then
            bereich.Rows(i).Delete
            geloescht = geloescht + 1
        End If
    Next i
    
    MsgBox geloescht & " leere Zeile(n) gelöscht.", vbInformation
End Sub

Sub UpperCaseUmwandeln()
    Dim auswahl As Range
    Set auswahl = Selection
    
    If auswahl.Cells.Count > 0 Then
        Dim zelle As Range
        For Each zelle In auswahl
            If Not IsEmpty(zelle.Value) Then
                zelle.Value = UCase(zelle.Value)
            End If
        Next zelle
        MsgBox "Fertig! " & auswahl.Cells.Count & " Zellen umgewandelt.", vbInformation
    Else
        MsgBox "Keine Zellen ausgewählt.", vbExclamation
    End If
End Sub
