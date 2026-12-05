Attribute VB_Name = "Modul3"
Option Explicit

' ================================================================
'  Modul3: Vertretungsplan als zweite Datenquelle
'
'  Statt Tabelle1 (Untis-Export, ein Monat) koennen die Tabellen
'  "Vertretungen" und "Entfaelle" aus der Vertretungsplan-Datei
'  (z.B. Vertretung_2026_27.xlsx) eingelesen werden. Diese Tabellen
'  umfassen mehrere Monate, daher wird beim Einlesen der Monat
'  abgefragt.
'
'  Tabelle "Abrechnungsmonat" (wird automatisch angelegt):
'  haelt fest, aus welcher Quelle und fuer welchen Monat die Werte
'  in der Uebersicht stammen. PDFs erstellen und LBV-Formular
'  erstellen lesen Monat und Jahr von dort, wenn die Quelle
'  "Vertretungen/Entfaelle" ist. Bei Quelle Tabelle1 (oder wenn die
'  Tabelle fehlt) bleibt alles wie bisher.
'
'  Zaehlung je Lehrer und Monat:
'    Vertretungen = Zeilen der Tabelle Vertretungen mit
'                   VertretungsLehrer = Lehrer, Art nicht Entfall oder
'                   Raumvertretung und VertretungsLehrer <> OriginalLehrer
'                   (Verlegung durch dieselbe Lehrkraft zaehlt nicht).
'                   Zaehlwert > 0 -> zu zaehlende Vertretung,
'                   sonst nicht zu zaehlende Vertretung.
'    Entfaelle    = Zeilen der Tabelle Entfaelle mit Lehrkraft = Lehrer
'                   (dort sind gebuchte Entfaelle, Kalender und
'                   "nicht verhindert" bereits zusammengefuehrt).
'                   Zaehlung = 0 -> nicht zu zaehlender Entfall.
'    Summenwert   = Summe Zaehlwert (Vertretungen) + Summe Zaehlung (Entfaelle)
' ================================================================

Private Const BLATT_ABR As String = "Abrechnungsmonat"
Private Const BLATT_VERT As String = "Vertretungen"

' Spalten der Tabelle Vertretungen (0 = Spalte fehlt)
Private vKopf As Long, vLast As Long
Private vDatum As Long, vStunde As Long, vArt As Long, vGrund As Long
Private vOL As Long, vVL As Long, vKlassen As Long, vFach As Long
Private vZW As Long, vBem As Long, vSonder As Long, vZKomm As Long
' Spalten der Tabelle Entfaelle
Private eKopf As Long, eLast As Long
Private eDatum As Long, eStunde As Long, eKlassen As Long, eFach As Long
Private eLehrer As Long, eAnlass As Long, eGrund As Long, eZaehl As Long
Private eSonder As Long, eKomm As Long
' Daten (Zeile/Spalte wie im Blatt)
Private datenV As Variant, datenE As Variant

Private Function BlattEntf() As String
    BlattEntf = "Entf" & Chr(228) & "lle"
End Function

Private Function QuelleVPText() As String
    QuelleVPText = "Vertretungen/Entf" & Chr(228) & "lle"
End Function

' ================================================================
'  MAKRO: Vertretungsplan importieren
'  Kopiert die Tabellen "Vertretungen" und "Entfaelle" aus der
'  Vertretungsplan-Datei in diese Arbeitsmappe (nur Werte) und bietet
'  danach an, den Monat zu waehlen und die Uebersicht zu befuellen.
' ================================================================
Sub VertretungsplanImportieren()
    Dim quelldatei As String
    With Application.FileDialog(msoFileDialogFilePicker)
        .Title = "Vertretungsplan-Datei w" & Chr(228) & "hlen (mit Tabellen Vertretungen und Entf" & Chr(228) & "lle)"
        .Filters.Clear
        .Filters.Add "Excel-Dateien", "*.xlsx; *.xlsm; *.xls; *.xlsb"
        .Filters.Add "Alle Dateien", "*.*"
        .AllowMultiSelect = False
        If .Show <> -1 Then Exit Sub
        quelldatei = .SelectedItems(1)
    End With
    If LCase(quelldatei) = LCase(ThisWorkbook.FullName) Then
        MsgBox "Bitte die Vertretungsplan-Datei w" & Chr(228) & "hlen, nicht diese Arbeitsmappe.", vbExclamation
        Exit Sub
    End If

    If MsgBox("Die Tabellen 'Vertretungen' und '" & BlattEntf() & "' dieser Arbeitsmappe werden" & vbLf & _
              "vollst" & Chr(228) & "ndig ersetzt (bzw. neu angelegt)." & vbLf & vbLf & _
              "Quelle: " & quelldatei & vbLf & vbLf & "Fortfahren?", vbYesNo + vbQuestion, _
              "Vertretungsplan importieren") = vbNo Then Exit Sub

    Dim wbQ As Workbook, wbX As Workbook, schonOffen As Boolean
    Dim aktiv As Object, fehlerText As String
    Set aktiv = ActiveSheet
    Application.ScreenUpdating = False
    On Error GoTo FehlerImport

    ' Ist die Datei schon geoeffnet, wird sie benutzt und danach nicht geschlossen
    For Each wbX In Application.Workbooks
        If LCase(wbX.FullName) = LCase(quelldatei) Then Set wbQ = wbX: schonOffen = True: Exit For
    Next wbX
    If wbQ Is Nothing Then Set wbQ = Workbooks.Open(quelldatei, UpdateLinks:=0, ReadOnly:=True)

    Dim qV As Worksheet, qE As Worksheet
    Set qV = BlattHolen(wbQ, BLATT_VERT)
    Set qE = BlattHolen(wbQ, BlattEntf())
    If qV Is Nothing Or qE Is Nothing Then
        If Not schonOffen Then wbQ.Close SaveChanges:=False
        ThisWorkbook.Activate
        aktiv.Activate
        Application.ScreenUpdating = True
        MsgBox "In der gew" & Chr(228) & "hlten Datei fehlt die Tabelle 'Vertretungen' und/oder '" & BlattEntf() & "':" & _
               vbLf & quelldatei & vbLf & vbLf & "Es wurde nichts ge" & Chr(228) & "ndert.", vbExclamation, "Vertretungsplan importieren"
        Exit Sub
    End If

    Dim anzV As Long, anzE As Long
    anzV = BlattKopieren(qV, BLATT_VERT)
    anzE = BlattKopieren(qE, BlattEntf())

    If Not schonOffen Then wbQ.Close SaveChanges:=False
    Set wbQ = Nothing
    ThisWorkbook.Activate
    aktiv.Activate
    Application.ScreenUpdating = True
    On Error GoTo 0

    AbrSetzen "Letzter Import", QuelleVPText()
    AbrSetzen "Importierte Datei", quelldatei
    AbrSetzen "Importiert am", Now

    If Not VPLaden(True) Then Exit Sub

    If MsgBox("Import fertig:" & vbLf & _
              "  Vertretungen: " & anzV & " Zeilen" & vbLf & _
              "  " & BlattEntf() & ": " & anzE & " Zeilen" & vbLf & vbLf & _
              "Jetzt den Abrechnungsmonat w" & Chr(228) & "hlen und die " & Chr(220) & "bersicht bef" & Chr(252) & "llen?", _
              vbYesNo + vbQuestion, "Vertretungsplan importieren") = vbYes Then
        Modul1.SummenEinlesenIntern 2
    End If
    Exit Sub

FehlerImport:
    fehlerText = Err.Description
    On Error Resume Next
    If Not wbQ Is Nothing And Not schonOffen Then wbQ.Close SaveChanges:=False
    ThisWorkbook.Activate
    aktiv.Activate
    Application.CutCopyMode = False
    Application.ScreenUpdating = True
    MsgBox "Fehler beim Import:" & vbLf & fehlerText, vbCritical, "Vertretungsplan importieren"
End Sub

' Blatt (nur Werte und Zahlenformate) in diese Arbeitsmappe kopieren.
' Rueckgabe: Anzahl Datenzeilen unter der Kopfzeile
Private Function BlattKopieren(wsQ As Worksheet, ByVal zielName As String) As Long
    Dim wsZ As Worksheet
    Set wsZ = BlattHolen(ThisWorkbook, zielName)
    If wsZ Is Nothing Then
        Set wsZ = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        wsZ.Name = zielName
    End If
    wsZ.Cells.Clear

    Dim ur As Range, lastR As Long, lastC As Long
    Set ur = wsQ.UsedRange
    lastR = ur.Row + ur.Rows.Count - 1
    lastC = ur.Column + ur.Columns.Count - 1
    wsQ.Range(wsQ.Cells(1, 1), wsQ.Cells(lastR, lastC)).Copy
    wsZ.Cells(1, 1).PasteSpecial Paste:=xlPasteValuesAndNumberFormats
    Application.CutCopyMode = False

    Dim kopf As Long: kopf = KopfZeile(wsZ)
    If kopf > 0 Then
        wsZ.Rows(kopf).Font.Bold = True
        wsZ.Range(wsZ.Cells(kopf, 1), wsZ.Cells(lastR, lastC)).Columns.AutoFit
        BlattKopieren = lastR - kopf
    Else
        BlattKopieren = lastR
    End If
End Function

' ================================================================
'  Quelle fuer "Summen einlesen" waehlen
'  Rueckgabe: 0 = Abbruch, 1 = Tabelle1, 2 = Vertretungen/Entfaelle
'  Gefragt wird nur, wenn beide Quellen Daten enthalten.
' ================================================================
Public Function QuelleWaehlen() As Long
    Dim ws1 As Worksheet, t1 As Boolean, vp As Boolean
    QuelleWaehlen = 0
    Set ws1 = BlattHolen(ThisWorkbook, "Tabelle1")
    If Not ws1 Is Nothing Then t1 = (Application.WorksheetFunction.CountA(ws1.Cells) > 0)
    vp = Not (BlattHolen(ThisWorkbook, BLATT_VERT) Is Nothing) And Not (BlattHolen(ThisWorkbook, BlattEntf()) Is Nothing)

    If Not t1 And Not vp Then
        MsgBox "Es gibt keine Daten zum Einlesen." & vbLf & vbLf & _
               "Bitte zuerst 'Tabelle1 importieren' oder 'Vertretungsplan importieren'.", vbExclamation, "Summen einlesen"
        Exit Function
    End If
    If t1 And Not vp Then QuelleWaehlen = 1: Exit Function
    If vp And Not t1 Then QuelleWaehlen = 2: Exit Function

    ' Beide vorhanden: vorausgewaehlt ist die zuletzt importierte Quelle
    Dim vorwahl As Long
    vorwahl = IIf(Left(Norm(AbrWert("Letzter Import")), 12) = "vertretungen", vbDefaultButton2, vbDefaultButton1)
    Dim antwort As VbMsgBoxResult
    antwort = MsgBox("Woraus soll die " & Chr(220) & "bersicht bef" & Chr(252) & "llt werden?" & vbLf & vbLf & _
                     "[Ja]" & vbTab & "Tabelle1 (Untis-Export, ein Monat - wie bisher)" & vbLf & vbLf & _
                     "[Nein]" & vbTab & "Tabellen Vertretungen und " & BlattEntf() & vbLf & _
                     vbTab & "(mehrere Monate - der Monat wird anschlie" & Chr(223) & "end abgefragt)", _
                     vbYesNoCancel + vbQuestion + vorwahl, "Summen einlesen")
    Select Case antwort
        Case vbYes: QuelleWaehlen = 1
        Case vbNo:  QuelleWaehlen = 2
    End Select
End Function

' ================================================================
'  Monat abfragen. Zeigt die in den Tabellen enthaltenen Monate an.
'  Vorschlag: Vormonat (falls in den Daten), sonst letzter Monat.
' ================================================================
Public Function MonatAbfragen(ByRef monat As Long, ByRef jahr As Long) As Boolean
    MonatAbfragen = False
    If Not VPLaden(True) Then Exit Function

    Dim cntV As Object, cntE As Object, alle As Object
    Set cntV = CreateObject("Scripting.Dictionary")
    Set cntE = CreateObject("Scripting.Dictionary")
    Set alle = CreateObject("Scripting.Dictionary")
    Dim r As Long, d As Date, key As Long

    For r = vKopf + 1 To vLast
        d = ZD(datenV, r, vDatum)
        If d > 0 Then
            If VertretungsLehrer(r) <> "" Then
                key = CLng(Year(d)) * 100 + Month(d)
                cntV(key) = cntV(key) + 1
                alle(key) = True
            End If
        End If
    Next r
    For r = eKopf + 1 To eLast
        d = ZD(datenE, r, eDatum)
        If d > 0 And ZT(datenE, r, eLehrer) <> "" Then
            key = CLng(Year(d)) * 100 + Month(d)
            cntE(key) = cntE(key) + 1
            alle(key) = True
        End If
    Next r

    ' Monate sortieren
    Dim keys() As Long, anz As Long, k As Variant, i As Long, j As Long, tmp As Long
    anz = alle.Count
    ReDim keys(IIf(anz > 0, anz - 1, 0))
    i = 0
    For Each k In alle.keys
        keys(i) = CLng(k): i = i + 1
    Next k
    For i = 1 To anz - 1
        tmp = keys(i): j = i - 1
        Do While j >= 0
            If keys(j) <= tmp Then Exit Do
            keys(j + 1) = keys(j): j = j - 1
        Loop
        keys(j + 1) = tmp
    Next i

    Dim liste As String, nV As Long, nE As Long
    liste = ""
    For i = 0 To anz - 1
        nV = 0: nE = 0
        If cntV.Exists(keys(i)) Then nV = cntV(keys(i))
        If cntE.Exists(keys(i)) Then nE = cntE(keys(i))
        liste = liste & "  " & Format(keys(i) Mod 100, "00") & "/" & (keys(i) \ 100) & "   " & _
                MonatName(keys(i) Mod 100) & ":  " & nV & " Vertretungen, " & nE & " " & BlattEntf() & vbLf
    Next i
    If liste = "" Then liste = "  (keine Eintr" & Chr(228) & "ge)" & vbLf

    Dim vorMonat As Date, vorschlag As Long
    vorMonat = DateAdd("m", -1, Date)
    vorschlag = CLng(Year(vorMonat)) * 100 + Month(vorMonat)
    If Not alle.Exists(vorschlag) And anz > 0 Then vorschlag = keys(anz - 1)

    Dim eingabe As String
    Do
        eingabe = InputBox("F" & Chr(252) & "r welchen Monat soll die " & Chr(220) & "bersicht bef" & Chr(252) & "llt werden?" & vbLf & vbLf & _
                           "In den Tabellen enthalten:" & vbLf & liste & vbLf & _
                           "Eingabe z.B. 11/2026 oder November 2026:", _
                           "Abrechnungsmonat w" & Chr(228) & "hlen", _
                           Format(vorschlag Mod 100, "00") & "/" & (vorschlag \ 100))
        If Trim(eingabe) = "" Then Exit Function
        If MonatParsen(eingabe, keys, anz, monat, jahr) Then Exit Do
        MsgBox "Eingabe nicht erkannt: " & eingabe & vbLf & vbLf & _
               "Bitte Monat und Jahr eingeben, z.B. 11/2026.", vbExclamation, "Abrechnungsmonat"
    Loop

    If Not alle.Exists(jahr * 100 + monat) Then
        If MsgBox("F" & Chr(252) & "r " & MonatName(monat) & " " & jahr & " enthalten die Tabellen keine Eintr" & Chr(228) & "ge." & vbLf & vbLf & _
                  "Trotzdem einlesen? (alle Werte werden 0)", vbYesNo + vbQuestion, "Abrechnungsmonat") = vbNo Then Exit Function
    End If
    MonatAbfragen = True
End Function

' "11/2026", "11.2026", "11-26", "November 2026", "nov 26" oder nur "11"
' (dann Jahr aus den Daten, falls eindeutig)
Private Function MonatParsen(ByVal s As String, keys() As Long, ByVal anz As Long, _
                             ByRef m As Long, ByRef y As Long) As Boolean
    Dim t As String, teile() As String, p0 As String, p1 As String, i As Long, treffer As Long
    MonatParsen = False
    m = 0: y = 0
    t = LCase(Trim(s))
    t = Replace(t, ".", "/"): t = Replace(t, "-", "/"): t = Replace(t, " ", "/")
    Do While InStr(t, "//") > 0: t = Replace(t, "//", "/"): Loop
    If Left(t, 1) = "/" Then t = Mid(t, 2)
    If Right(t, 1) = "/" Then t = Left(t, Len(t) - 1)
    If t = "" Then Exit Function
    teile = Split(t, "/")
    If UBound(teile) > 1 Then Exit Function
    p0 = teile(0)
    If UBound(teile) = 1 Then p1 = teile(1)

    If IsNumeric(p0) Then
        m = CLng(p0)
    ElseIf Len(p0) >= 3 Then
        For i = 1 To 12
            If Left(Norm(MonatName(i)), 3) = Left(Norm(p0), 3) Then m = i: Exit For
        Next i
    End If
    If m < 1 Or m > 12 Then Exit Function

    If p1 <> "" Then
        If Not IsNumeric(p1) Then Exit Function
        y = CLng(p1)
        If y < 100 Then y = y + 2000
        If y < 2000 Or y > 2100 Then Exit Function
    Else
        treffer = 0
        For i = 0 To anz - 1
            If keys(i) Mod 100 = m Then y = keys(i) \ 100: treffer = treffer + 1
        Next i
        If treffer <> 1 Then Exit Function
    End If
    MonatParsen = True
End Function

' ================================================================
'  Summen eines Monats in die Uebersicht schreiben
'  (Spalten wurden vom Aufrufer ermittelt bzw. angelegt und geleert).
'  Lehrer der Uebersicht ohne Eintraege im Monat bekommen 0.
'  Rueckgabe: Kuerzel aus den Tabellen, die in der Uebersicht fehlen
' ================================================================
Public Function VPSummenSchreiben(ws3 As Worksheet, ByVal lastRow3 As Long, _
    ByVal monat As Long, ByVal jahr As Long, ByVal colSumme As Long, ByVal colEntfG As Long, _
    ByVal colEntfN As Long, ByVal colVert As Long, ByVal colVertN As Long) As String

    VPSummenSchreiben = ""
    If Not VPLaden(True) Then Exit Function

    ' je Lehrer: (0) Summe, (1) Entfaelle gesamt, (2) nicht zu zaehlende Entfaelle,
    '            (3) zu zaehlende Vertretungen, (4) nicht zu zaehlende Vertretungen, (5) Kuerzel
    Dim werte As Object: Set werte = CreateObject("Scripting.Dictionary")
    Dim r As Long, d As Date, kz As String, w As Double, a As Variant
    Dim key As Long: key = jahr * 100 + monat

    For r = vKopf + 1 To vLast
        d = ZD(datenV, r, vDatum)
        If d > 0 Then
            If CLng(Year(d)) * 100 + Month(d) = key Then
                kz = VertretungsLehrer(r)
                If kz <> "" Then
                    w = ZN(datenV, r, vZW)
                    a = LehrerWerte(werte, kz)
                    a(0) = a(0) + w
                    If w > 0 Then a(3) = a(3) + w Else a(4) = a(4) + 1
                    werte(LCase(kz)) = a
                End If
            End If
        End If
    Next r

    For r = eKopf + 1 To eLast
        d = ZD(datenE, r, eDatum)
        If d > 0 Then
            If CLng(Year(d)) * 100 + Month(d) = key Then
                kz = ZT(datenE, r, eLehrer)
                If kz <> "" Then
                    w = ZN(datenE, r, eZaehl)
                    a = LehrerWerte(werte, kz)
                    a(0) = a(0) + w
                    a(1) = a(1) + 1
                    If w = 0 Then a(2) = a(2) + 1
                    werte(LCase(kz)) = a
                End If
            End If
        End If
    Next r

    Dim gefunden As Object: Set gefunden = CreateObject("Scripting.Dictionary")
    For r = 2 To lastRow3
        kz = LCase(ZelleText(ws3.Cells(r, 1)))
        If kz <> "" Then
            If werte.Exists(kz) Then
                a = werte(kz)
                gefunden(kz) = True
            Else
                a = Array(0, 0, 0, 0, 0, "")
            End If
            ws3.Cells(r, colSumme).Value = a(0)
            ws3.Cells(r, colEntfG).Value = a(1)
            ws3.Cells(r, colEntfN).Value = a(2)
            ws3.Cells(r, colVert).Value = a(3)
            ws3.Cells(r, colVertN).Value = a(4)
        End If
    Next r

    Dim liste As String, k As Variant
    liste = ""
    For Each k In werte.keys
        If Not gefunden.Exists(k) Then
            a = werte(k)
            liste = liste & IIf(liste = "", "", vbLf) & a(5)
        End If
    Next k
    VPSummenSchreiben = liste
End Function

Private Function LehrerWerte(werte As Object, ByVal kz As String) As Variant
    If werte.Exists(LCase(kz)) Then
        LehrerWerte = werte(LCase(kz))
    Else
        LehrerWerte = Array(0#, 0&, 0&, 0#, 0&, kz)
    End If
End Function

' ================================================================
'  Detailzeilen eines Lehrers fuer die Mehrarbeitsuebersicht (PDF)
'  Format wie aus Tabelle1: 9 Felder, durch Tab getrennt:
'  Datum, Stunde, Art, Wert, Zaehler, Fach, Klasse(n), Grund, Text
'  Zaehler = laufende Summe der Werte (chronologisch).
' ================================================================
Public Sub VPDetailZeilen(ByVal kuerzel As String, ByVal monat As Long, ByVal jahr As Long, _
                          ByRef detailZeilen() As String, ByRef anzDetail As Integer)
    anzDetail = 0
    ReDim detailZeilen(0)
    If monat < 1 Or jahr < 2000 Then Exit Sub
    If Not VPLaden(False) Then Exit Sub

    Dim sk() As Double, teilA() As String, teilB() As String, wv() As Double
    Dim n As Long: n = 0
    Dim key As Long: key = jahr * 100 + monat
    Dim r As Long, d As Date, std As String, txt As String

    For r = vKopf + 1 To vLast
        d = ZD(datenV, r, vDatum)
        If d > 0 Then
            If CLng(Year(d)) * 100 + Month(d) = key Then
                If LCase(VertretungsLehrer(r)) = LCase(kuerzel) Then
                    ReDim Preserve sk(n): ReDim Preserve teilA(n): ReDim Preserve teilB(n): ReDim Preserve wv(n)
                    std = ZT(datenV, r, vStunde)
                    sk(n) = CDbl(d) * 100 + Val(std)
                    wv(n) = ZN(datenV, r, vZW)
                    teilA(n) = Feld(Day(d) & "." & Month(d) & ".") & vbTab & Feld(WT(d) & "/" & std) & vbTab & _
                               Feld(ZT(datenV, r, vArt))
                    txt = TextVerbinden(ZT(datenV, r, vZKomm), ZT(datenV, r, vBem))
                    If Norm(ZT(datenV, r, vSonder)) = "ja" Then txt = "Sondergrund" & IIf(txt <> "", ": " & txt, "")
                    teilB(n) = Feld(ZT(datenV, r, vFach)) & vbTab & Feld(Replace(ZT(datenV, r, vKlassen), ";", ", ")) & vbTab & _
                               Feld(ZT(datenV, r, vGrund)) & vbTab & Feld(txt)
                    n = n + 1
                End If
            End If
        End If
    Next r

    Dim grund As String, anlass As String
    For r = eKopf + 1 To eLast
        d = ZD(datenE, r, eDatum)
        If d > 0 Then
            If CLng(Year(d)) * 100 + Month(d) = key Then
                If LCase(ZT(datenE, r, eLehrer)) = LCase(kuerzel) Then
                    ReDim Preserve sk(n): ReDim Preserve teilA(n): ReDim Preserve teilB(n): ReDim Preserve wv(n)
                    std = ZT(datenE, r, eStunde)
                    sk(n) = CDbl(d) * 100 + Val(std)
                    wv(n) = ZN(datenE, r, eZaehl)
                    teilA(n) = Feld(Day(d) & "." & Month(d) & ".") & vbTab & Feld(WT(d) & "/" & std) & vbTab & "Entfall"
                    grund = ZT(datenE, r, eGrund)
                    anlass = ZT(datenE, r, eAnlass)
                    If anlass <> "" Then grund = IIf(grund <> "", grund & " (" & anlass & ")", anlass)
                    txt = ZT(datenE, r, eKomm)
                    If Norm(ZT(datenE, r, eSonder)) = "ja" Then txt = "Sondergrund" & IIf(txt <> "", ": " & txt, "")
                    teilB(n) = Feld(ZT(datenE, r, eFach)) & vbTab & Feld(ZT(datenE, r, eKlassen)) & vbTab & _
                               Feld(grund) & vbTab & Feld(txt)
                    n = n + 1
                End If
            End If
        End If
    Next r
    If n = 0 Then Exit Sub

    ' chronologisch sortieren (Einfuegesortierung, stabil)
    Dim i As Long, j As Long, tS As Double, tA As String, tB As String, tW As Double
    For i = 1 To n - 1
        tS = sk(i): tA = teilA(i): tB = teilB(i): tW = wv(i)
        j = i - 1
        Do While j >= 0
            If sk(j) <= tS Then Exit Do
            sk(j + 1) = sk(j): teilA(j + 1) = teilA(j): teilB(j + 1) = teilB(j): wv(j + 1) = wv(j)
            j = j - 1
        Loop
        sk(j + 1) = tS: teilA(j + 1) = tA: teilB(j + 1) = tB: wv(j + 1) = tW
    Next i

    Dim zaehler As Double: zaehler = 0
    ReDim detailZeilen(n - 1)
    For i = 0 To n - 1
        zaehler = zaehler + wv(i)
        detailZeilen(i) = teilA(i) & vbTab & ZahlTxt(wv(i)) & vbTab & ZahlTxt(zaehler) & vbTab & teilB(i)
    Next i
    anzDetail = n
End Sub

' Vor- und Nachname aus Tabelle Pseudonyme (Spalte Pseudonym oder Name = Kuerzel)
Public Function NameAusPseudonyme(ByVal kuerzel As String) As String
    Dim ws As Worksheet, r As Long, lastR As Long
    NameAusPseudonyme = ""
    Set ws = BlattHolen(ThisWorkbook, "Pseudonyme")
    If ws Is Nothing Then Exit Function
    lastR = ws.Cells(ws.Rows.Count, "A").End(xlUp).Row
    For r = 2 To lastR
        If LCase(ZelleText(ws.Cells(r, 1))) = LCase(kuerzel) Or LCase(ZelleText(ws.Cells(r, 2))) = LCase(kuerzel) Then
            NameAusPseudonyme = Trim(ZelleText(ws.Cells(r, 4)) & " " & ZelleText(ws.Cells(r, 3)))
            Exit Function
        End If
    Next r
End Function

' ================================================================
'  Tabelle "Abrechnungsmonat"
' ================================================================

' True = die Werte der Uebersicht stammen aus Vertretungen/Entfaelle
Public Function QuelleIstVertretungsplan() As Boolean
    QuelleIstVertretungsplan = (Left(Norm(AbrWert("Quelle")), 12) = "vertretungen")
End Function

Public Function AbrMonat() As Long
    AbrMonat = CLng(Val(AbrWert("Monat")))
End Function

Public Function AbrJahr() As Long
    AbrJahr = CLng(Val(AbrWert("Jahr")))
End Function

' Nach "Summen einlesen" aufrufen.
' vp = False (Tabelle1): nur eintragen, wenn die Tabelle schon existiert
Public Sub AbrechnungsmonatSetzen(ByVal vp As Boolean, ByVal monat As Long, ByVal jahr As Long)
    If vp Then
        AbrSetzen "Quelle", QuelleVPText()
        AbrSetzen "Abrechnungsmonat", MonatName(monat) & " " & jahr
        AbrSetzen "Monat", monat
        AbrSetzen "Jahr", jahr
        AbrSetzen "Zeitbereich", ZeitbereichText(monat, jahr)
    Else
        If BlattHolen(ThisWorkbook, BLATT_ABR) Is Nothing Then Exit Sub
        AbrSetzen "Quelle", "Tabelle1"
        AbrSetzen "Abrechnungsmonat", "(aus Tabelle1)"
        AbrSetzen "Monat", ""
        AbrSetzen "Jahr", ""
        AbrSetzen "Zeitbereich", ""
    End If
    AbrSetzen "Summen eingelesen am", Now
End Sub

' Rueckfrage vor PDFs / LBV-Formularen, welcher Monat in der Uebersicht steht.
' Bei Quelle Tabelle1 ohne Rueckfrage True.
Public Function AbrechnungsmonatBestaetigen(ByVal was As String) As Boolean
    AbrechnungsmonatBestaetigen = True
    If Not QuelleIstVertretungsplan() Then Exit Function
    Dim m As Long, j As Long
    m = AbrMonat(): j = AbrJahr()
    If m < 1 Or m > 12 Or j < 2000 Then
        MsgBox "In der Tabelle '" & BLATT_ABR & "' fehlt der Abrechnungsmonat." & vbLf & vbLf & _
               "Bitte 'Summen einlesen' erneut ausf" & Chr(252) & "hren.", vbExclamation, was
        AbrechnungsmonatBestaetigen = False
        Exit Function
    End If
    AbrechnungsmonatBestaetigen = (MsgBox("Die " & Chr(220) & "bersicht enth" & Chr(228) & "lt die Werte f" & Chr(252) & "r " & _
        MonatName(m) & " " & j & vbLf & "(eingelesen aus den Tabellen Vertretungen und " & BlattEntf() & ")." & vbLf & vbLf & _
        was & " f" & Chr(252) & "r diesen Monat?", vbOKCancel + vbQuestion, was) = vbOK)
End Function

Public Function AbrWert(ByVal schluessel As String) As String
    Dim ws As Worksheet, r As Long
    AbrWert = ""
    Set ws = BlattHolen(ThisWorkbook, BLATT_ABR)
    If ws Is Nothing Then Exit Function
    r = AbrZeile(ws, schluessel)
    If r > 0 Then AbrWert = ZelleText(ws.Cells(r, 2))
End Function

Public Sub AbrSetzen(ByVal schluessel As String, ByVal wert As Variant)
    Dim ws As Worksheet, r As Long
    Set ws = AbrBlatt()
    r = AbrZeile(ws, schluessel)
    If r = 0 Then
        r = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row + 1
        ws.Cells(r, 1).Value = schluessel
    End If
    With ws.Cells(r, 2)
        If VarType(wert) = vbDate Then
            .NumberFormat = "dd.mm.yyyy hh:mm"
        ElseIf VarType(wert) = vbString Then
            .NumberFormat = "@"
        Else
            .NumberFormat = "General"
        End If
        .HorizontalAlignment = xlLeft
        .Value = wert
    End With
End Sub

' Wie AbrSetzen, aber nur wenn die Tabelle schon existiert
Public Sub AbrSetzenWennVorhanden(ByVal schluessel As String, ByVal wert As Variant)
    If BlattHolen(ThisWorkbook, BLATT_ABR) Is Nothing Then Exit Sub
    AbrSetzen schluessel, wert
End Sub

Private Function AbrBlatt() As Worksheet
    Dim ws As Worksheet
    Set ws = BlattHolen(ThisWorkbook, BLATT_ABR)
    If ws Is Nothing Then
        Dim aktiv As Object: Set aktiv = ActiveSheet
        Set ws = ThisWorkbook.Worksheets.Add(After:=ThisWorkbook.Sheets(ThisWorkbook.Sheets.Count))
        ws.Name = BLATT_ABR
        Dim namen As Variant, i As Long
        namen = Array("Schl" & Chr(252) & "ssel", "Quelle", "Abrechnungsmonat", "Monat", "Jahr", "Zeitbereich", _
                      "Summen eingelesen am", "Letzter Import", "Importierte Datei", "Importiert am")
        For i = 0 To UBound(namen)
            ws.Cells(i + 1, 1).Value = namen(i)
        Next i
        ws.Cells(1, 2).Value = "Wert"
        ws.Rows(1).Font.Bold = True
        ws.Columns(1).ColumnWidth = 24
        ws.Columns(2).ColumnWidth = 40
        ws.Cells(1, 4).Value = "Hinweis"
        ws.Cells(1, 4).Font.Bold = True
        ws.Cells(2, 4).Value = "Wird von den Makros geschrieben (Summen einlesen, Importieren)."
        ws.Cells(3, 4).Value = "Gibt an, aus welcher Quelle und f" & Chr(252) & "r welchen Monat die Werte in der " & _
                               Chr(220) & "bersicht stammen."
        ws.Cells(4, 4).Value = "PDFs erstellen und LBV-Formular erstellen lesen Monat und Jahr von hier, " & _
                               "wenn die Quelle 'Vertretungen/Entf" & Chr(228) & "lle' ist."
        ws.Cells(5, 4).Value = "Bitte nicht von Hand " & Chr(228) & "ndern, sondern 'Summen einlesen' erneut ausf" & _
                               Chr(252) & "hren."
        aktiv.Activate
    End If
    Set AbrBlatt = ws
End Function

Private Function AbrZeile(ws As Worksheet, ByVal schluessel As String) As Long
    Dim r As Long, lastR As Long, s As String
    AbrZeile = 0
    s = Norm(schluessel)
    lastR = ws.Cells(ws.Rows.Count, 1).End(xlUp).Row
    For r = 1 To lastR
        If Norm(ZelleText(ws.Cells(r, 1))) = s Then AbrZeile = r: Exit Function
    Next r
End Function

' ================================================================
'  Tabellen Vertretungen / Entfaelle lesen
' ================================================================
Private Function VPLaden(ByVal mitMeldung As Boolean) As Boolean
    Dim wsV As Worksheet, wsE As Worksheet, fehlt As String
    VPLaden = False
    Set wsV = BlattHolen(ThisWorkbook, BLATT_VERT)
    Set wsE = BlattHolen(ThisWorkbook, BlattEntf())
    If wsV Is Nothing Or wsE Is Nothing Then
        If mitMeldung Then MsgBox "Die Tabellen 'Vertretungen' und '" & BlattEntf() & "' fehlen in dieser Arbeitsmappe." & vbLf & vbLf & _
                                  "Bitte zuerst 'Vertretungsplan importieren'.", vbExclamation, "Vertretungsplan"
        Exit Function
    End If

    fehlt = ""
    vKopf = KopfZeile(wsV)
    eKopf = KopfZeile(wsE)
    If vKopf = 0 Then fehlt = fehlt & "  Vertretungen: Kopfzeile mit 'Datum'" & vbLf
    If eKopf = 0 Then fehlt = fehlt & "  " & BlattEntf() & ": Kopfzeile mit 'Datum'" & vbLf

    If vKopf > 0 Then
        vDatum = SpalteSuchen(wsV, vKopf, "datum")
        vStunde = SpalteSuchen(wsV, vKopf, "stunde")
        vArt = SpalteSuchen(wsV, vKopf, "art")
        vGrund = SpalteSuchen(wsV, vKopf, "grund")
        vOL = SpalteSuchen(wsV, vKopf, "originallehrer")
        vVL = SpalteSuchen(wsV, vKopf, "vertretungslehrer")
        vKlassen = SpalteSuchen(wsV, vKopf, "klassen|klasse|klasse(n)")
        vFach = SpalteSuchen(wsV, vKopf, "fach")
        vZW = SpalteSuchen(wsV, vKopf, "zaehlwert")
        vBem = SpalteSuchen(wsV, vKopf, "bemerkung")
        vSonder = SpalteSuchen(wsV, vKopf, "sondergrund")
        vZKomm = SpalteSuchen(wsV, vKopf, "zaehlkommentar")
        If vStunde = 0 Then fehlt = fehlt & "  Vertretungen: Stunde" & vbLf
        If vArt = 0 Then fehlt = fehlt & "  Vertretungen: Art" & vbLf
        If vOL = 0 Then fehlt = fehlt & "  Vertretungen: OriginalLehrer" & vbLf
        If vVL = 0 Then fehlt = fehlt & "  Vertretungen: VertretungsLehrer" & vbLf
        If vZW = 0 Then fehlt = fehlt & "  Vertretungen: Zaehlwert" & vbLf
    End If
    If eKopf > 0 Then
        eDatum = SpalteSuchen(wsE, eKopf, "datum")
        eStunde = SpalteSuchen(wsE, eKopf, "stunde")
        eKlassen = SpalteSuchen(wsE, eKopf, "klassen|klasse|klasse(n)")
        eFach = SpalteSuchen(wsE, eKopf, "fach")
        eLehrer = SpalteSuchen(wsE, eKopf, "lehrkraft|lehrer")
        eAnlass = SpalteSuchen(wsE, eKopf, "anlass")
        eGrund = SpalteSuchen(wsE, eKopf, "grund")
        eZaehl = SpalteSuchen(wsE, eKopf, "zaehlung|zaehlwert")
        eSonder = SpalteSuchen(wsE, eKopf, "sondergrund")
        eKomm = SpalteSuchen(wsE, eKopf, "kommentar")
        If eStunde = 0 Then fehlt = fehlt & "  " & BlattEntf() & ": Stunde" & vbLf
        If eLehrer = 0 Then fehlt = fehlt & "  " & BlattEntf() & ": Lehrkraft" & vbLf
        If eZaehl = 0 Then fehlt = fehlt & "  " & BlattEntf() & ": Z" & Chr(228) & "hlung" & vbLf
    End If

    If fehlt <> "" Then
        If mitMeldung Then MsgBox "In den importierten Tabellen fehlen Spalten:" & vbLf & vbLf & fehlt & vbLf & _
                                  "Bitte die Vertretungsplan-Datei pr" & Chr(252) & "fen und neu importieren.", vbExclamation, "Vertretungsplan"
        Exit Function
    End If

    vLast = wsV.Cells(wsV.Rows.Count, vDatum).End(xlUp).Row
    eLast = wsE.Cells(wsE.Rows.Count, eDatum).End(xlUp).Row
    datenV = wsV.Range(wsV.Cells(1, 1), wsV.Cells(vLast, LetzteSpalte(wsV, vKopf))).Value
    datenE = wsE.Range(wsE.Cells(1, 1), wsE.Cells(eLast, LetzteSpalte(wsE, eKopf))).Value
    VPLaden = True
End Function

' VertretungsLehrer einer Zeile der Tabelle Vertretungen, wenn die Zeile
' als Vertretung zaehlt (sonst "")
Private Function VertretungsLehrer(ByVal r As Long) As String
    Dim art As String, vl As String
    VertretungsLehrer = ""
    art = Norm(ZT(datenV, r, vArt))
    If art = "entfall" Or art = "raumvertretung" Then Exit Function
    vl = ZT(datenV, r, vVL)
    If vl = "" Then Exit Function
    If LCase(vl) = LCase(ZT(datenV, r, vOL)) Then Exit Function   ' z.B. Verlegung durch dieselbe Lehrkraft
    VertretungsLehrer = vl
End Function

' ================================================================
'  Allgemeine Hilfsfunktionen
' ================================================================
Private Function BlattHolen(wb As Workbook, ByVal nm As String) As Worksheet
    Dim ws As Worksheet
    For Each ws In wb.Worksheets
        If LCase(ws.Name) = LCase(nm) Then Set BlattHolen = ws: Exit Function
    Next ws
End Function

' Zeile mit "Datum" in einer der ersten Spalten (innerhalb der ersten 15 Zeilen)
Private Function KopfZeile(ws As Worksheet) As Long
    Dim r As Long, c As Long
    KopfZeile = 0
    For r = 1 To 15
        For c = 1 To 5
            If Norm(ZelleText(ws.Cells(r, c))) = "datum" Then KopfZeile = r: Exit Function
        Next c
    Next r
End Function

Private Function LetzteSpalte(ws As Worksheet, ByVal kopf As Long) As Long
    LetzteSpalte = ws.Cells(kopf, ws.Columns.Count).End(xlToLeft).Column
End Function

' Spalte per Kopfname (normalisiert, Alternativen mit | getrennt)
Private Function SpalteSuchen(ws As Worksheet, ByVal kopf As Long, ByVal namen As String) As Long
    Dim c As Long, lastC As Long, h As String, n As Variant
    SpalteSuchen = 0
    lastC = LetzteSpalte(ws, kopf)
    For c = 1 To lastC
        h = Norm(ZelleText(ws.Cells(kopf, c)))
        For Each n In Split(namen, "|")
            If h = n Then SpalteSuchen = c: Exit Function
        Next n
    Next c
End Function

' Klein, ohne Leerzeichen, Umlaute als ae/oe/ue/ss
Private Function Norm(ByVal s As String) As String
    s = LCase(Trim(s))
    s = Replace(s, Chr(228), "ae")
    s = Replace(s, Chr(246), "oe")
    s = Replace(s, Chr(252), "ue")
    s = Replace(s, Chr(223), "ss")
    s = Replace(s, " ", "")
    Norm = s
End Function

Private Function ZelleText(c As Range) As String
    ZelleText = ""
    If IsError(c.Value) Then Exit Function
    ZelleText = Trim(CStr(c.Value))
End Function

' Text aus dem Datenfeld (Spalte 0 = fehlt -> "")
Private Function ZT(arr As Variant, ByVal r As Long, ByVal c As Long) As String
    ZT = ""
    If c = 0 Then Exit Function
    If IsError(arr(r, c)) Then Exit Function
    ZT = Trim(CStr(arr(r, c)))
End Function

' Datum aus dem Datenfeld (0 = kein Datum)
Private Function ZD(arr As Variant, ByVal r As Long, ByVal c As Long) As Date
    Dim v As Variant
    ZD = 0
    If c = 0 Then Exit Function
    v = arr(r, c)
    If IsError(v) Or IsEmpty(v) Then Exit Function
    If VarType(v) = vbDate Then
        ZD = Int(v)
    ElseIf VarType(v) = vbString Then
        If IsDate(v) Then ZD = Int(CDate(v))
    ElseIf IsNumeric(v) Then
        If CDbl(v) > 0 Then ZD = Int(CDate(CDbl(v)))
    End If
End Function

' Zahl aus dem Datenfeld (leer / keine Zahl = 0)
Private Function ZN(arr As Variant, ByVal r As Long, ByVal c As Long) As Double
    Dim v As Variant
    ZN = 0
    If c = 0 Then Exit Function
    v = arr(r, c)
    If IsError(v) Then Exit Function
    If IsNumeric(v) Then ZN = CDbl(v)
End Function

' Feld fuer eine Detailzeile: keine Tabs/Zeilenumbrueche
Private Function Feld(ByVal s As String) As String
    s = Replace(s, vbTab, " ")
    s = Replace(s, vbCr, " ")
    s = Replace(s, vbLf, " ")
    Feld = Trim(s)
End Function

Private Function TextVerbinden(ByVal a As String, ByVal b As String) As String
    If a <> "" And b <> "" Then
        TextVerbinden = a & "; " & b
    Else
        TextVerbinden = a & b
    End If
End Function

Private Function ZahlTxt(ByVal x As Double) As String
    If x = Fix(x) Then
        ZahlTxt = CStr(CLng(x))
    Else
        ZahlTxt = Format(x, "0.0#")
    End If
End Function

' Wochentag kurz (Mo..So), unabhaengig von der Spracheinstellung
Private Function WT(ByVal d As Date) As String
    WT = Choose(Weekday(d, vbMonday), "Mo", "Di", "Mi", "Do", "Fr", "Sa", "So")
End Function

Public Function MonatName(ByVal m As Long) As String
    If m < 1 Or m > 12 Then MonatName = "": Exit Function
    MonatName = Choose(m, "Januar", "Februar", "M" & Chr(228) & "rz", "April", "Mai", "Juni", _
                       "Juli", "August", "September", "Oktober", "November", "Dezember")
End Function

' z.B. "1.11. - 30.11." (Format wie in Tabelle1)
Public Function ZeitbereichText(ByVal m As Long, ByVal y As Long) As String
    ZeitbereichText = "1." & m & ". - " & Day(DateSerial(y, m + 1, 0)) & "." & m & "."
End Function
