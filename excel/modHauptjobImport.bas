Attribute VB_Name = "modHauptjobImport"
Option Explicit

' Import der Hauptjob-Exporte aus der Stempelzeit-App.
' Läuft automatisch beim Öffnen der Mappe (Auto_Open) und kann über
' Entwicklertools > Makros > HauptjobImportieren auch von Hand gestartet werden.
'
' CSV-Datei: Hauptjob_JJJJMMTT-HHMMSS.csv, Spalten ID;Datum;Kommen;Gehen;Art
' (Art = Arbeit, Urlaub oder Krank; bei Urlaub und Krank sind Kommen und Gehen leer)

' Ordner, in denen nach Hauptjob_*.csv gesucht wird (alle vorhandenen werden durchsucht)
Private Const ORDNER_1 As String = "K:\Meine Ablage\Claude-Ablage\Stempelzeit\Hauptjob"
Private Const ORDNER_2 As String = "K:\Meine Ablage\Claude-Ablage\Stempelzeit"
Private Const ORDNER_3 As String = "K:\Meine Ablage\Claude-Ablage\Stempelzeit\Minijob"

Private Const ID_SPALTE As String = "L"     ' versteckte Spalte mit der App-ID
Private Const ERSTE_ZEILE As Long = 8
Private Const LETZTE_ZEILE As Long = 47
Private Const UEBERSICHT As String = "Übersicht"
Private Const UEB_ERSTE As Long = 17        ' erste Monatszeile in der Übersicht

Public Sub Auto_Open()
    HauptjobImportieren True
End Sub

Public Sub HauptjobImportieren(Optional ByVal still As Boolean = False)
    Dim ordner As Variant, liste As New Collection, n As Variant, datei As String
    Dim neu As Long, geaendert As Long, blaetter As Long, fehler As String, gefunden As Boolean
    Dim pfad As String, ziel As String

    For Each ordner In Array(ORDNER_1, ORDNER_2, ORDNER_3)
        If OrdnerDa(CStr(ordner)) Then
            gefunden = True
            DateienAusOrdner CStr(ordner), liste
        End If
    Next ordner

    ' zusätzlich: Ordner dieser Excel-Datei und dessen Unterordner "Hauptjob"
    ' (für alle, die die Vorlage ohne Google-Drive-Laufwerk K: nutzen)
    If ThisWorkbook.Path <> "" Then
        For Each ordner In Array(ThisWorkbook.Path, ThisWorkbook.Path & "\Hauptjob")
            If OrdnerDa(CStr(ordner)) Then DateienAusOrdner CStr(ordner), liste
        Next ordner
    End If

    If Not gefunden And liste.Count = 0 Then
        If still Then Exit Sub
        With Application.FileDialog(msoFileDialogFolderPicker)
            .Title = "Ordner mit den Hauptjob-Exporten wählen"
            If .Show <> -1 Then Exit Sub
            DateienAusOrdner .SelectedItems(1), liste
        End With
    End If

    If liste.Count = 0 Then
        If Not still Then MsgBox "Keine neuen Hauptjob-Exporte gefunden.", vbInformation, "Hauptjob-Import"
        Exit Sub
    End If

    Application.ScreenUpdating = False
    For Each n In liste
        DateiEinlesen CStr(n), neu, geaendert, blaetter, fehler
    Next n

    ' verarbeitete Dateien in den Unterordner "importiert" verschieben
    On Error Resume Next
    For Each n In liste
        pfad = Left(CStr(n), InStrRev(CStr(n), "\"))
        datei = Mid(CStr(n), InStrRev(CStr(n), "\") + 1)
        If Dir(pfad & "importiert", vbDirectory) = "" Then MkDir pfad & "importiert"
        ziel = pfad & "importiert\" & datei
        Kill ziel
        Name CStr(n) As ziel
    Next n
    On Error GoTo 0
    Application.ScreenUpdating = True

    If neu + geaendert + blaetter > 0 Or Not still Or fehler <> "" Then
        MsgBox neu & " neue und " & geaendert & " geänderte Hauptjob-Einträge übernommen." & _
               IIf(blaetter > 0, vbCrLf & blaetter & " neue(s) Monatsblatt/-blätter angelegt.", "") & _
               IIf(fehler <> "", vbCrLf & vbCrLf & "Nicht übernommen:" & fehler, ""), _
               vbInformation, "Hauptjob-Import"
    End If
End Sub

Private Function OrdnerDa(ByVal o As String) As Boolean
    On Error Resume Next
    OrdnerDa = (Dir(o, vbDirectory) <> "")
End Function

Private Sub DateienAusOrdner(ByVal ordner As String, ByRef liste As Collection)
    Dim datei As String
    If Right(ordner, 1) <> "\" Then ordner = ordner & "\"
    datei = Dir(ordner & "Hauptjob_*.csv")
    Do While datei <> ""
        On Error Resume Next            ' doppelte Pfade (gleicher Ordner zweimal) überspringen
        liste.Add ordner & datei, LCase(ordner & datei)
        On Error GoTo 0
        datei = Dir()
    Loop
End Sub

Private Sub DateiEinlesen(ByVal pfad As String, ByRef neu As Long, ByRef geaendert As Long, _
                          ByRef blaetter As Long, ByRef fehler As String)
    Dim stream As Object, inhalt As String, zeilen() As String, t() As String
    Dim i As Long, d As Date, kommen As Variant, gehen As Variant, frei As String

    Set stream = CreateObject("ADODB.Stream")
    stream.Type = 2
    stream.Charset = "utf-8"
    stream.Open
    stream.LoadFromFile pfad
    inhalt = stream.ReadText
    stream.Close
    If Left(inhalt, 1) = ChrW(&HFEFF) Then inhalt = Mid(inhalt, 2)

    zeilen = Split(Replace(inhalt, vbCr, ""), vbLf)
    For i = 1 To UBound(zeilen)                 ' Zeile 0 = Überschrift
        If Trim(zeilen(i)) <> "" Then
            t = Split(zeilen(i), ";")
            If UBound(t) >= 4 Then
                d = DateSerial(CInt(Mid(t(1), 7, 4)), CInt(Mid(t(1), 4, 2)), CInt(Left(t(1), 2)))
                Select Case LCase(Trim(t(4)))
                    Case "urlaub": frei = "Urlaub"
                    Case "krank": frei = "Krank"
                    Case Else: frei = ""
                End Select
                If frei <> "" Or Len(t(2)) < 5 Or Len(t(3)) < 5 Then
                    kommen = Empty: gehen = Empty
                Else
                    kommen = CDbl(TimeSerial(CInt(Left(t(2), 2)), CInt(Mid(t(2), 4, 2)), 0))
                    gehen = CDbl(TimeSerial(CInt(Left(t(3), 2)), CInt(Mid(t(3), 4, 2)), 0))
                End If
                EintragSchreiben CStr(t(0)), d, kommen, gehen, frei, neu, geaendert, blaetter, fehler
            End If
        End If
    Next i
End Sub

Private Sub EintragSchreiben(ByVal id As String, ByVal d As Date, ByVal kommen As Variant, ByVal gehen As Variant, _
                             ByVal art As String, ByRef neu As Long, ByRef geaendert As Long, _
                             ByRef blaetter As Long, ByRef fehler As String)
    Dim ws As Worksheet, r As Long, ziel As Long

    Set ws = MonatsblattHolen(d, blaetter, fehler)
    If ws Is Nothing Then Exit Sub
    If art = "Krank" Then KrankVorbereiten ws

    ' 1. Schon über die App-ID vorhanden?
    For r = ERSTE_ZEILE To LETZTE_ZEILE
        If CStr(ws.Range(ID_SPALTE & r).Value) = id Then ziel = r: Exit For
    Next r

    ' 2. Von Hand eingetragen (ohne ID): gleicher Tag und gleiche Kommen-Zeit bzw. gleicher Urlaubs-/Krankheitstag
    If ziel = 0 Then
        For r = ERSTE_ZEILE To LETZTE_ZEILE
            If CStr(ws.Range(ID_SPALTE & r).Value) = "" And IsDate(ws.Range("B" & r).Value) Then
                If Int(ws.Range("B" & r).Value) = Int(d) Then
                    If art <> "" Then
                        If ws.Range("E" & r).Value = art Then ziel = r: Exit For
                    ElseIf ws.Range("E" & r).Value <> "Urlaub" And ws.Range("E" & r).Value <> "Krank" And IsNumeric(ws.Range("C" & r).Value) _
                           And Not IsEmpty(ws.Range("C" & r).Value) Then
                        If Abs(ws.Range("C" & r).Value - kommen) < 0.0001 Then ziel = r: Exit For
                    End If
                End If
            End If
        Next r
    End If

    If ziel > 0 Then
        If Int(ws.Range("B" & ziel).Value) = Int(d) And CStr(ws.Range(ID_SPALTE & ziel).Value) = id _
           And GleicheZeit(ws.Range("C" & ziel).Value, kommen) And GleicheZeit(ws.Range("D" & ziel).Value, gehen) _
           And CStr(ws.Range("E" & ziel).Value) = art Then
            Exit Sub                             ' unverändert
        End If
        geaendert = geaendert + 1
    Else
        ' 3. erste freie Zeile
        For r = ERSTE_ZEILE To LETZTE_ZEILE
            If CStr(ws.Range("B" & r).Value) = "" Then ziel = r: Exit For
        Next r
        If ziel = 0 Then
            fehler = fehler & vbCrLf & "- " & Format(d, "dd.mm.yyyy") & ": Blatt """ & ws.Name & """ ist voll"
            Exit Sub
        End If
        neu = neu + 1
    End If

    ws.Range("B" & ziel).Value = d
    ws.Range("C" & ziel).Value = kommen
    ws.Range("D" & ziel).Value = gehen
    ws.Range("E" & ziel).Value = art
    ws.Range(ID_SPALTE & ziel).Value = id
End Sub

' Rüstet ein Monatsblatt aus einer älteren Vorlage für Krankheitstage nach:
' Vertragsstunden x Stundenlohn ohne Zuschlag, Sollstunden ohne Krankheitstage.
Private Sub KrankVorbereiten(ByVal ws As Worksheet)
    Dim r As Long, f As String

    If ws.Range("I5").Value = "Krankheitstage" Then Exit Sub
    ws.Range("I5").Font.Size = ws.Range("G5").Font.Size
    ws.Range("I5").Font.Color = ws.Range("G5").Font.Color
    ws.Range("I6").Font.Size = ws.Range("G6").Font.Size
    ws.Range("I6").Font.Color = ws.Range("G6").Font.Color
    ws.Range("I5:I6").HorizontalAlignment = xlCenter
    ws.Range("I5").VerticalAlignment = xlBottom
    ws.Range("I6").NumberFormat = "0"
    ws.Range("I5").Value = "Krankheitstage"
    ws.Range("I6").Formula = "=COUNTIF(E" & ERSTE_ZEILE & ":E" & LETZTE_ZEILE & ",""Krank"")"
    ws.Range("D6").Formula = "=(F6-G6-I6)*E4"

    For r = ERSTE_ZEILE To LETZTE_ZEILE
        f = ws.Range("J" & r).Formula
        ws.Range("J" & r).Formula = "=IF(AND(B" & r & "<>"""",E" & r & "=""Krank""),$E$4*$C$4," & Mid(f, 2) & ")"
    Next r

    ' Auswahlliste und Farbe (nur Aussehen; der Import läuft auch ohne)
    On Error Resume Next
    With ws.Range("E" & ERSTE_ZEILE & ":E" & LETZTE_ZEILE).Validation
        .Delete
        .Add Type:=xlValidateList, AlertStyle:=xlValidAlertStop, Formula1:="Arbeit,Urlaub,Krank"
        .IgnoreBlank = True
    End With
    For r = ERSTE_ZEILE To LETZTE_ZEILE
        With ws.Range("B" & r & ":K" & r).FormatConditions.Add(Type:=xlExpression, Formula1:="=$E$" & r & "=""Krank""")
            .Interior.Color = RGB(255, 228, 204)
            .Font.Color = RGB(154, 52, 18)
        End With
    Next r
    On Error GoTo 0
End Sub

Private Function GleicheZeit(ByVal a As Variant, ByVal b As Variant) As Boolean
    If IsEmpty(a) Or CStr(a) = "" Then
        GleicheZeit = IsEmpty(b)
    ElseIf IsEmpty(b) Then
        GleicheZeit = False
    Else
        GleicheZeit = (Abs(CDbl(a) - CDbl(b)) < 0.0001)
    End If
End Function

' Liefert das Monatsblatt zu d. Fehlt es und liegt der Monat nach dem letzten vorhandenen,
' werden alle fehlenden Monate bis dahin als Kopie des letzten Monats angelegt.
Private Function MonatsblattHolen(ByVal d As Date, ByRef blaetter As Long, ByRef fehler As String) As Worksheet
    Dim ws As Worksheet, letztes As Worksheet, letzterMonat As Date, ziel As Date

    ziel = DateSerial(Year(d), Month(d), 1)
    On Error Resume Next
    Set ws = ThisWorkbook.Worksheets(BlattName(ziel))
    On Error GoTo 0
    If Not ws Is Nothing Then Set MonatsblattHolen = ws: Exit Function

    Set letztes = LetztesMonatsblatt()
    If letztes Is Nothing Then
        fehler = fehler & vbCrLf & "- " & Format(d, "dd.mm.yyyy") & ": kein Monatsblatt als Vorlage gefunden"
        Exit Function
    End If
    letzterMonat = letztes.Range("B4").Value
    If ziel < letzterMonat Then
        fehler = fehler & vbCrLf & "- " & Format(d, "dd.mm.yyyy") & ": Blatt """ & BlattName(ziel) & """ fehlt"
        Exit Function
    End If

    Do While letzterMonat < ziel
        Set letztes = NeuesMonatsblatt(letztes)
        letzterMonat = letztes.Range("B4").Value
        blaetter = blaetter + 1
    Loop
    Set MonatsblattHolen = letztes
End Function

Private Function LetztesMonatsblatt() As Worksheet
    Dim ws As Worksheet, best As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        If IstMonatsblatt(ws) Then
            If best Is Nothing Then
                Set best = ws
            ElseIf ws.Range("B4").Value > best.Range("B4").Value Then
                Set best = ws
            End If
        End If
    Next ws
    Set LetztesMonatsblatt = best
End Function

Private Function IstMonatsblatt(ByVal ws As Worksheet) As Boolean
    On Error Resume Next
    If IsDate(ws.Range("B4").Value) And ws.Range("B7").Value = "Datum" Then
        IstMonatsblatt = (ws.Name = BlattName(ws.Range("B4").Value))
    End If
End Function

Private Function NeuesMonatsblatt(ByVal vorlage As Worksheet) As Worksheet
    Dim ws As Worksheet, monat As Date, z As Variant, u As Worksheet, r As Long

    monat = DateSerial(Year(vorlage.Range("B4").Value), Month(vorlage.Range("B4").Value) + 1, 1)
    vorlage.Copy After:=vorlage
    Set ws = ThisWorkbook.Worksheets(vorlage.Index + 1)
    ws.Name = BlattName(monat)
    ws.Range("B4").Value = monat

    ' Eingaben leeren
    ws.Range("B" & ERSTE_ZEILE & ":E" & LETZTE_ZEILE).ClearContents
    ws.Range("K" & ERSTE_ZEILE & ":" & ID_SPALTE & LETZTE_ZEILE).ClearContents

    ' Lohn, Zuschlag, Vertrag, Urlaubszuschlag vom Vormonat übernehmen
    For Each z In Array("C4", "D4", "E4", "F4")
        ws.Range(z).Formula = "='" & vorlage.Name & "'!" & z
        ws.Range(z).Font.Color = RGB(0, 128, 0)
        ws.Range(z).Interior.Pattern = xlNone
    Next z

    ' Zeile in der Übersicht anhängen
    On Error Resume Next
    Set u = ThisWorkbook.Worksheets(UEBERSICHT)
    On Error GoTo 0
    If Not u Is Nothing Then
        r = u.Cells(u.Rows.Count, "B").End(xlUp).Row + 1
        If r < UEB_ERSTE Then r = UEB_ERSTE
        If r > UEB_ERSTE Then u.Rows(r - 1).Copy u.Rows(r)
        u.Range("B" & r).Value = ws.Name
        u.Range("C" & r).Formula = "=YEAR('" & ws.Name & "'!B4)"
        u.Range("D" & r).Formula = "='" & ws.Name & "'!C6"
        u.Range("E" & r).Formula = "='" & ws.Name & "'!D6"
        u.Range("F" & r).Formula = "='" & ws.Name & "'!E6"
        u.Range("G" & r).Formula = "='" & ws.Name & "'!H6"
        u.Range("H" & r).Formula = "='" & ws.Name & "'!G6"
        u.Range("I" & r).Formula = "='" & ws.Name & "'!J4"
    End If
    Set NeuesMonatsblatt = ws
End Function

Private Function BlattName(ByVal d As Date) As String
    BlattName = Array("Januar", "Februar", "März", "April", "Mai", "Juni", "Juli", _
                      "August", "September", "Oktober", "November", "Dezember")(Month(d) - 1) & " " & Year(d)
End Function
