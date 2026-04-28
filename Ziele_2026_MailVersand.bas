'---------------------------------------------------------------------------
' Makro: Ziele_2026_MailVersand
' Zweck: Pro Zeile im Excel eine personalisierte Ziele-Mail via Outlook senden
' Voraussetzung: Excel-Datei offen, Outlook klassisch installiert & geöffnet
'---------------------------------------------------------------------------

Option Explicit

' ===== KONFIGURATION =====
Const EMAIL_DOMAIN  As String = "@firma.ch"
Const EMAIL_SUBJECT As String = "Deine Ziele 2026"
Const COL_NAME      As Long = 11   ' Spalte K = UID_B (Nachname Vorname)
Const COL_START     As Long = 24   ' Spalte X  = erste Zielspalte
Const COL_END       As Long = 34   ' Spalte AH = letzte Zielspalte
Const ROW_HEADER    As Long = 1    ' Zeile mit Spaltentiteln
Const ROW_DATA_FROM As Long = 2    ' Erste Datenzeile
' =========================

Sub SendeZieleMails()

    Dim ws          As Worksheet
    Dim outlookApp  As Object
    Dim outlookMail As Object
    Dim lastRow     As Long
    Dim r           As Long
    Dim c           As Long
    Dim colHeader   As String
    Dim cellVal     As Variant
    Dim emailAddr   As String
    Dim personName  As String
    Dim rawName     As String
    Dim htmlBody    As String
    Dim tableRows   As String
    Dim sentCount   As Long
    Dim skippedCols As Long
    Dim answer      As VbMsgBoxResult

    ' Sicherheitsabfrage
    answer = MsgBox("Sollen jetzt alle Ziele-Mails versendet werden?" & vbCrLf & _
                    "Bitte stelle sicher, dass du die Testmail zuerst geprüft hast.", _
                    vbYesNo + vbQuestion, "Mail-Versand bestätigen")
    If answer = vbNo Then Exit Sub

    Set ws = ActiveSheet   ' oder: Worksheets("TabName") anpassen falls nötig
    lastRow = ws.Cells(ws.Rows.Count, COL_NAME).End(xlUp).Row

    ' Outlook-Instanz holen (bestehende oder neue)
    On Error Resume Next
    Set outlookApp = GetObject(, "Outlook.Application")
    If outlookApp Is Nothing Then
        Set outlookApp = CreateObject("Outlook.Application")
    End If
    On Error GoTo ErrHandler

    sentCount = 0

    For r = ROW_DATA_FROM To lastRow

        rawName = Trim(CStr(ws.Cells(r, COL_NAME).Value))

        ' Leere Zeilen überspringen
        If rawName = "" Then GoTo NextRow

        ' --- E-Mail-Adresse aufbauen ---
        emailAddr = BuildEmailAddress(rawName, EMAIL_DOMAIN)
        If emailAddr = "" Then
            MsgBox "Zeile " & r & ": Ungültiger Name '" & rawName & "' – wird übersprungen.", _
                   vbExclamation
            GoTo NextRow
        End If

        ' --- Anzeigename: "Vorname Nachname" ---
        personName = BuildDisplayName(rawName)

        ' --- Tabellenzeilen für Spalten X bis AH aufbauen ---
        tableRows = ""
        skippedCols = 0

        For c = COL_START To COL_END
            colHeader = Trim(CStr(ws.Cells(ROW_HEADER, c).Value))
            cellVal = ws.Cells(r, c).Value

            ' Felder mit Wert 0 (oder leer) ausblenden
            If IsEmpty(cellVal) Then GoTo NextCol
            If IsNumeric(cellVal) Then
                If CDbl(cellVal) = 0 Then GoTo NextCol
            End If

            ' Tabellen-Zeile anhängen
            tableRows = tableRows & _
                "<tr>" & _
                "  <td style='padding:6px 12px;border:1px solid #ddd;font-weight:bold;" & _
                "      background-color:#f5f7fa;white-space:nowrap;'>" & _
                    HtmlEncode(colHeader) & _
                "</td>" & _
                "  <td style='padding:6px 12px;border:1px solid #ddd;'>" & _
                    HtmlEncode(CStr(cellVal)) & _
                "</td>" & _
                "</tr>"
NextCol:
        Next c

        ' Falls alle Felder 0 sind, trotzdem Mail senden (mit Hinweis)
        If tableRows = "" Then
            tableRows = "<tr><td colspan='2' style='padding:6px 12px;color:#888;'>" & _
                        "Keine Zielwerte erfasst.</td></tr>"
        End If

        ' --- HTML-Mail zusammenbauen ---
        htmlBody = _
            "<html><body style='font-family:Calibri,Arial,sans-serif;font-size:13px;color:#222;'>" & _
            "<p>Guten Tag " & HtmlEncode(personName) & "</p>" & _
            "<p>Nachfolgend findest du deine persönlichen Ziele für das Jahr 2026:</p>" & _
            "<table style='border-collapse:collapse;min-width:400px;'>" & _
            "  <thead><tr>" & _
            "    <th style='padding:8px 12px;background:#004A8F;color:#fff;text-align:left;" & _
            "               border:1px solid #003a72;'>Ziel</th>" & _
            "    <th style='padding:8px 12px;background:#004A8F;color:#fff;text-align:left;" & _
            "               border:1px solid #003a72;'>Wert</th>" & _
            "  </tr></thead>" & _
            "  <tbody>" & tableRows & "</tbody>" & _
            "</table>" & _
            "<p style='margin-top:20px;'>Bei Fragen stehe ich dir gerne zur Verfügung.</p>" & _
            "<p>Freundliche Grüsse</p>" & _
            "</body></html>"

        ' --- Outlook-Mail erstellen und senden ---
        Set outlookMail = outlookApp.CreateItem(0)  ' 0 = olMailItem
        With outlookMail
            .To = emailAddr
            .Subject = EMAIL_SUBJECT
            .HTMLBody = htmlBody
            .Send   ' <-- .Display zum Prüfen, .Send zum direkten Versand
        End With
        Set outlookMail = Nothing

        sentCount = sentCount + 1
NextRow:
    Next r

    MsgBox "Fertig! " & sentCount & " Mails wurden versendet.", vbInformation, "Abgeschlossen"
    Exit Sub

ErrHandler:
    MsgBox "Fehler " & Err.Number & ": " & Err.Description, vbCritical, "Fehler"

End Sub

'---------------------------------------------------------------------------
' Hilfsfunktion: E-Mail-Adresse aus "Nachname Vorname" bauen
' Ergebnis: vorname.nachname@firma.ch  (Umlaute ersetzt, Kleinbuchstaben)
'---------------------------------------------------------------------------
Private Function BuildEmailAddress(rawName As String, domain As String) As String
    Dim parts() As String
    Dim vorname As String
    Dim nachname As String

    parts = Split(rawName, " ")
    If UBound(parts) < 1 Then
        BuildEmailAddress = ""
        Exit Function
    End If

    ' Format: "Nachname Vorname" → erster Teil = Nachname, zweiter = Vorname
    ' Bei mehreren Teilen: alles ausser dem letzten = Nachname
    vorname = Trim(parts(UBound(parts)))
    If UBound(parts) = 1 Then
        nachname = Trim(parts(0))
    Else
        ' Doppelnamen im Nachnamen zusammenfügen
        Dim i As Long
        nachname = ""
        For i = 0 To UBound(parts) - 1
            nachname = nachname & parts(i)
        Next i
    End If

    vorname = NormalizeString(vorname)
    nachname = NormalizeString(nachname)

    BuildEmailAddress = LCase(vorname) & "." & LCase(nachname) & domain
End Function

'---------------------------------------------------------------------------
' Hilfsfunktion: Anzeigename "Vorname Nachname" aus "Nachname Vorname"
'---------------------------------------------------------------------------
Private Function BuildDisplayName(rawName As String) As String
    Dim parts() As String
    parts = Split(rawName, " ")
    If UBound(parts) < 1 Then
        BuildDisplayName = rawName
        Exit Function
    End If
    ' Letztes Token = Vorname, Rest = Nachname
    Dim vorname As String
    Dim nachname As String
    Dim i As Long
    vorname = parts(UBound(parts))
    nachname = ""
    For i = 0 To UBound(parts) - 1
        If nachname <> "" Then nachname = nachname & " "
        nachname = nachname & parts(i)
    Next i
    BuildDisplayName = vorname & " " & nachname
End Function

'---------------------------------------------------------------------------
' Hilfsfunktion: Umlaute/Sonderzeichen ersetzen für E-Mail-Adresse
'---------------------------------------------------------------------------
Private Function NormalizeString(s As String) As String
    Dim result As String
    result = s
    ' Umlaute
    result = Replace(result, Chr(228), "ae")  ' ä
    result = Replace(result, Chr(246), "oe")  ' ö
    result = Replace(result, Chr(252), "ue")  ' ü
    result = Replace(result, Chr(196), "ae")  ' Ä
    result = Replace(result, Chr(214), "oe")  ' Ö
    result = Replace(result, Chr(220), "ue")  ' Ü
    result = Replace(result, Chr(223), "ss")  ' ß
    ' Akzente (französisch/italienisch)
    result = Replace(result, Chr(233), "e")   ' é
    result = Replace(result, Chr(232), "e")   ' è
    result = Replace(result, Chr(234), "e")   ' ê
    result = Replace(result, Chr(224), "a")   ' à
    result = Replace(result, Chr(226), "a")   ' â
    result = Replace(result, Chr(238), "i")   ' î
    result = Replace(result, Chr(239), "i")   ' ï
    result = Replace(result, Chr(244), "o")   ' ô
    result = Replace(result, Chr(249), "u")   ' ù
    result = Replace(result, Chr(251), "u")   ' û
    result = Replace(result, Chr(231), "c")   ' ç
    ' Bindestriche/Leerzeichen entfernen
    result = Replace(result, "-", "")
    result = Replace(result, " ", "")
    result = Replace(result, "'", "")
    NormalizeString = result
End Function

'---------------------------------------------------------------------------
' Hilfsfunktion: HTML-Sonderzeichen escapen
'---------------------------------------------------------------------------
Private Function HtmlEncode(s As String) As String
    Dim result As String
    result = s
    result = Replace(result, "&", "&amp;")
    result = Replace(result, "<", "&lt;")
    result = Replace(result, ">", "&gt;")
    result = Replace(result, """", "&quot;")
    HtmlEncode = result
End Function
