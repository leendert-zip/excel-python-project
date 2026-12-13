Option Explicit
' =====================================================================
' Knoppen Excel 2.0 - Vollegrondsgroente.net   (versie 3, met activiteiten)
' Plak deze code in het codevenster van "ThisWorkbook" (in sommige
' Nederlandse versies heet dit "DezeWerkmap"), NIET in een tabblad.
' Stond er eerder code in "Blad3 (Invoer)"? Haal die daar dan weg.
' Let op: de kolomnamen in de tabellen niet veranderen, de code zoekt
' de kolommen op naam.
' =====================================================================

Private beheer As Boolean

Private Function DataBladen() As Variant
    DataBladen = Array("Bedrijven", "Contactpersonen", "Contactmomenten", "Gewassen", "Activiteiten", "Activiteitenlijst", "Snel overzicht", "Cijfers", "Archief", "Lijsten")
End Function

' ---------- Bij openen: alleen de dagelijkse tabbladen tonen ----------
Private Sub Workbook_Open()
    beheer = False
    On Error Resume Next
    ThisWorkbook.Worksheets("Zoeken").Activate
    VerbergData
    On Error GoTo 0
End Sub

' Terug op een dagelijks tabblad? Dan de datatabbladen weer verbergen.
Private Sub Workbook_SheetActivate(ByVal Sh As Object)
    ' Zoeken altijd terug naar het begin, zodat het gele zoekvak in beeld is
    If Sh.Name = "Zoeken" Or Sh.Name = "Te doen" Or Sh.Name = "Klantkaart" Or Sh.Name = "Activiteitenkaart" Then
        On Error Resume Next
        ActiveWindow.ScrollColumn = 1
        Sh.Range("B3").Select
        On Error GoTo 0
    End If
    If beheer Then Exit Sub
    Select Case Sh.Name
        Case "Uitleg", "Zoeken", "Te doen", "Klantkaart", "Activiteitenkaart", "Invoer"
            VerbergData
    End Select
End Sub

Private Sub VerbergData()
    Dim nm As Variant, ws As Worksheet
    Application.ScreenUpdating = False
    For Each nm In DataBladen()
        Set ws = Nothing
        On Error Resume Next
        Set ws = ThisWorkbook.Worksheets(CStr(nm))
        On Error GoTo 0
        If Not ws Is Nothing Then
            If Not ws Is ActiveSheet Then ws.Visible = xlSheetHidden
        End If
    Next nm
    Application.ScreenUpdating = True
End Sub

Private Sub ToonAlles()
    Dim ws As Worksheet
    For Each ws In ThisWorkbook.Worksheets
        ws.Visible = xlSheetVisible
    Next ws
End Sub

' ---------- Welke knop is aangeklikt? ----------
Private Sub Workbook_SheetFollowHyperlink(ByVal Sh As Object, ByVal Target As Hyperlink)
    Dim c As Range, r As Long
    Set c = Target.Range
    r = c.Row
    Select Case Sh.Name
        Case "Invoer"
            If Not Intersect(c, Veld("btn_gesprek")) Is Nothing Then
                GesprekOpslaan
            ElseIf Not Intersect(c, Veld("btn_klant")) Is Nothing Then
                NieuweKlantOpslaan
            ElseIf Not Intersect(c, Veld("btn_persoon")) Is Nothing Then
                ContactpersoonOpslaan
            ElseIf Not Intersect(c, Veld("btn_activiteit")) Is Nothing Then
                ActiviteitOpslaan
            ElseIf Not Intersect(c, Veld("btn_deelnemer")) Is Nothing Then
                DeelnemerOpslaan
            ElseIf Not Intersect(c, Veld("btn_leeg")) Is Nothing Then
                If MsgBox("Alle gele vakjes leegmaken?", vbYesNo + vbQuestion) = vbYes Then
                    LeegMaken "in_g_"
                    LeegMaken "in_k_"
                    LeegMaken "in_p_"
                    LeegMaken "in_a_"
                    LeegMaken "in_d_"
                End If
            End If
        Case "Uitleg"
            If Not Intersect(c, Veld("btn_toon")) Is Nothing Then
                beheer = True
                ToonAlles
                MsgBox "Alle tabbladen zijn zichtbaar (beheer)." & vbCrLf & "Klik op 'tabbladen weer verbergen' als je klaar bent.", vbInformation
            ElseIf Not Intersect(c, Veld("btn_verberg")) Is Nothing Then
                beheer = False
                VerbergData
            End If
        Case "Zoeken"
            If r < 7 Or r > 31 Then Exit Sub
            Select Case c.Column
                Case 12: ActieAfronden Sh.Cells(r, 18).Value
                Case 13: NaarNotitie CStr(Sh.Cells(r, 1).Value)
                Case 14: OpenKlantkaart CStr(Sh.Cells(r, 1).Value)
            End Select
        Case "Klantkaart"
            If c.Address = "$G$3" Then NaarNotitie CStr(Sh.Range("K4").Value)
        Case "Activiteitenkaart"
            If c.Address = "$G$31" Then
                NaarAanmelden CStr(Sh.Range("L32").Value)
            ElseIf r >= 8 And r <= 27 And c.Column = 9 Then
                ToonActiviteit Sh, CStr(Sh.Cells(r, 5).Value)
            ElseIf r >= 40 And r <= 99 And c.Column = 9 Then
                OpenKlantkaart CStr(Sh.Cells(r, 5).Value)
            End If
        Case "Te doen"
            If r < 7 Or r > 56 Then Exit Sub
            Select Case c.Column
                Case 9: ActieAfronden Sh.Cells(r, 12).Value
                Case 10: NaarNotitie CStr(Sh.Cells(r, 3).Value)
            End Select
    End Select
End Sub

' ---------- Knoppen in Zoeken en Te doen ----------
Private Sub ActieAfronden(ByVal cmrij As Variant)
    Dim lo As ListObject, wat As String, bij As String
    If CStr(cmrij) = "" Then Exit Sub
    Set lo = Tabel("tblContact")
    If lo.DataBodyRange.Cells(cmrij, lo.ListColumns("Afgerond").Index).Value <> "Nee" Then Exit Sub
    wat = CStr(lo.DataBodyRange.Cells(cmrij, lo.ListColumns("Vervolgactie").Index).Value)
    bij = CStr(lo.DataBodyRange.Cells(cmrij, lo.ListColumns("Bedrijfsnaam (auto)").Index).Value)
    If MsgBox("Actie afronden?" & vbCrLf & vbCrLf & wat & vbCrLf & "bij " & bij, vbYesNo + vbQuestion, "Afronden") = vbNo Then Exit Sub
    Zet lo, CLng(cmrij), "Afgerond", "Ja"
    Klaar "De actie is afgerond."
End Sub

Private Sub NaarNotitie(ByVal bedrijfsnaam As String)
    If bedrijfsnaam = "" Then Exit Sub
    ThisWorkbook.Worksheets("Invoer").Activate
    LeegMaken "in_g_"
    Veld("in_g_klant").Value = bedrijfsnaam
    Veld("in_g_persoon").Select
End Sub

Private Sub OpenKlantkaart(ByVal bedrijfsnaam As String)
    Dim ws As Worksheet
    If bedrijfsnaam = "" Then Exit Sub
    Set ws = ThisWorkbook.Worksheets("Klantkaart")
    ws.Range("B3").Value = bedrijfsnaam
    ws.Activate
End Sub

Private Sub ToonActiviteit(ByVal Sh As Worksheet, ByVal naam As String)
    If naam = "" Then Exit Sub
    Sh.Range("B31").Value = naam
    On Error Resume Next
    ActiveWindow.ScrollRow = 29
    Sh.Range("B31").Select
    On Error GoTo 0
End Sub

Private Sub NaarAanmelden(ByVal naam As String)
    If naam = "" Then Exit Sub
    ThisWorkbook.Worksheets("Invoer").Activate
    LeegMaken "in_d_"
    Veld("in_d_activiteit").Value = naam
    On Error Resume Next
    ActiveWindow.ScrollRow = 78
    Veld("in_d_klant").Select
    On Error GoTo 0
End Sub

Private Sub OpenBedrijf(ByVal rij As Variant)
    Dim ws As Worksheet
    If CStr(rij) = "" Then Exit Sub
    Set ws = ThisWorkbook.Worksheets("Bedrijven")
    ws.Visible = xlSheetVisible
    ws.Activate
    ws.Cells(CLng(rij) + 1, 1).Select
    MsgBox "Dit is het bedrijf in de tabel Bedrijven." & vbCrLf & "Klik daarna weer op het tabblad Zoeken; dit tabblad verdwijnt dan vanzelf.", vbInformation
End Sub

' ---------- Hulpfuncties ----------
Private Function Veld(ByVal naam As String) As Range
    Set Veld = ThisWorkbook.Names(naam).RefersToRange
End Function

Private Function W(ByVal naam As String) As String
    W = Trim(CStr(Veld(naam).Value))
End Function

Private Function Tabel(ByVal naam As String) As ListObject
    Dim ws As Worksheet, lo As ListObject
    For Each ws In ThisWorkbook.Worksheets
        For Each lo In ws.ListObjects
            If lo.Name = naam Then
                Set Tabel = lo
                Exit Function
            End If
        Next lo
    Next ws
End Function

Private Function KolActieVoor() As String
    ' Kolomnaam "Actie voor" met twee keer o-accent (via ChrW, zodat plakken altijd goed gaat)
    KolActieVoor = "Actie v" & ChrW(243) & ChrW(243) & "r"
End Function

Private Sub Zet(lo As ListObject, ByVal rij As Long, ByVal kolom As String, ByVal waarde As Variant)
    lo.DataBodyRange.Cells(rij, lo.ListColumns(kolom).Index).Value = waarde
End Sub

Private Sub ZetVeld(lo As ListObject, ByVal rij As Long, ByVal kolom As String, ByVal veldnaam As String)
    If W(veldnaam) <> "" Then Zet lo, rij, kolom, W(veldnaam)
End Sub

Private Function NieuweRij(lo As ListObject) As Long
    ' Een nieuwe tabel heeft soms één lege rij: die eerst gebruiken
    If lo.ListRows.Count = 1 Then
        If IsEmpty(lo.DataBodyRange.Cells(1, 1).Value) Then NieuweRij = 1: Exit Function
    End If
    lo.ListRows.Add
    NieuweRij = lo.ListRows.Count
End Function

Private Function KlantRij(ByVal nr As Variant) As Long
    Dim r As Variant
    r = Application.Match(nr, Tabel("tblBedrijven").ListColumns("Klantnummer").DataBodyRange, 0)
    If IsError(r) Then KlantRij = 0 Else KlantRij = CLng(r)
End Function

Private Sub LeegMaken(ByVal prefix As String)
    Dim nm As Name, rng As Range
    For Each nm In ThisWorkbook.Names
        If Left(nm.Name, Len(prefix)) = prefix Then
            Set rng = Nothing
            On Error Resume Next
            Set rng = nm.RefersToRange
            On Error GoTo 0
            If Not rng Is Nothing Then
                If Not rng.HasFormula Then rng.MergeArea.ClearContents
            End If
        End If
    Next nm
    If prefix = "in_g_" Then Veld("in_g_afronden").Value = "Nee"
    If prefix = "in_k_" Then Veld("in_k_land").Value = "Nederland"
    If prefix = "in_a_" Then Veld("in_a_soort").Value = "Evenement"
    If prefix = "in_d_" Then Veld("in_d_rol").Value = "Deelnemer"
End Sub

Private Sub Klaar(ByVal bericht As String)
    Application.ScreenUpdating = True
    ThisWorkbook.Save
    MsgBox bericht & vbCrLf & "Het bestand is opgeslagen.", vbInformation, "Opgeslagen"
End Sub

Private Sub Fout(ByVal bericht As String)
    MsgBox bericht, vbExclamation, "Nog niet opgeslagen"
End Sub

' ---------- 1. Gesprek of notitie ----------
Private Sub GesprekOpslaan()
    Dim nr As Variant, rij As Long, i As Long, lo As ListObject
    Dim actieDatum As Variant, gewijzigd As Boolean, afgerond As Long

    If W("in_g_klant") = "" Then Fout "Kies eerst een klant (blok 1).": Exit Sub
    nr = Veld("in_g_klantnr").Value
    If CStr(nr) = "" Then Fout "Er is niet precies 1 klant gevonden. Typ meer letters of kies de naam uit het lijstje.": Exit Sub
    If W("in_g_medewerker") = "" Then Fout "Vul in wie het gesprek voerde (Medewerker).": Exit Sub
    If W("in_g_besproken") = "" Then Fout "Vul in wat er besproken is.": Exit Sub
    actieDatum = Empty
    If W("in_g_actievoor") <> "" Then
        If Not IsDate(Veld("in_g_actievoor").Value) Then
            Fout "De datum bij 'Voor welke datum' klopt niet. Schrijf bijvoorbeeld 24-11-2026."
            Exit Sub
        End If
        actieDatum = CDate(Veld("in_g_actievoor").Value)
    End If

    Application.ScreenUpdating = False
    Set lo = Tabel("tblContact")

    ' eerdere open acties afronden
    If W("in_g_afronden") = "Ja" And lo.ListRows.Count > 0 Then
        For i = 1 To lo.ListRows.Count
            If CStr(lo.DataBodyRange.Cells(i, lo.ListColumns("Klantnummer").Index).Value) = CStr(nr) Then
                If lo.DataBodyRange.Cells(i, lo.ListColumns("Afgerond").Index).Value = "Nee" Then
                    Zet lo, i, "Afgerond", "Ja"
                    afgerond = afgerond + 1
                End If
            End If
        Next i
    End If

    ' nieuw contactmoment
    rij = NieuweRij(lo)
    Zet lo, rij, "Datum", Date
    Zet lo, rij, "Klantnummer", nr
    ZetVeld lo, rij, "Contactpersoon", "in_g_persoon"
    ZetVeld lo, rij, "Soort", "in_g_soort"
    ZetVeld lo, rij, "Medewerker", "in_g_medewerker"
    ZetVeld lo, rij, "Onderwerp / samenvatting", "in_g_besproken"
    ZetVeld lo, rij, "Vervolgactie", "in_g_vervolg"
    If Not IsEmpty(actieDatum) Then Zet lo, rij, KolActieVoor(), actieDatum
    If W("in_g_vervolg") = "" Then
        Zet lo, rij, "Afgerond", "Ja"
    Else
        Zet lo, rij, "Afgerond", "Nee"
    End If

    ' gewijzigde klantgegevens
    Set lo = Tabel("tblBedrijven")
    rij = KlantRij(nr)
    If rij > 0 Then
        If W("in_g_tel") <> "" Then Zet lo, rij, "Telefoon", W("in_g_tel"): gewijzigd = True
        If W("in_g_adres") <> "" Then Zet lo, rij, "Adres", W("in_g_adres"): gewijzigd = True
        If W("in_g_postcode") <> "" Then Zet lo, rij, "Postcode", W("in_g_postcode"): gewijzigd = True
        If W("in_g_plaats") <> "" Then Zet lo, rij, "Plaats", W("in_g_plaats"): gewijzigd = True
        If W("in_g_status") <> "" Then Zet lo, rij, "Status", W("in_g_status"): gewijzigd = True
        If gewijzigd Then
            Zet lo, rij, "Laatst gewijzigd", Date
            Zet lo, rij, "Gewijzigd door", W("in_g_medewerker")
        End If
    End If

    LeegMaken "in_g_"
    Dim msg As String
    msg = "Het gesprek is opgeslagen bij Contactmomenten."
    If afgerond > 0 Then msg = msg & vbCrLf & afgerond & " eerdere open actie(s) op Afgerond gezet."
    If gewijzigd Then msg = msg & vbCrLf & "De klantgegevens zijn bijgewerkt."
    Klaar msg
End Sub

' ---------- 2. Nieuwe klant ----------
Private Sub NieuweKlantOpslaan()
    Dim lo As ListObject, lo2 As ListObject, rij As Long, r2 As Long, nr As Variant

    If W("in_k_naam") = "" Or W("in_k_plaats") = "" Or W("in_k_medewerker") = "" Then
        Fout "Vul minimaal Bedrijfsnaam, Plaats en 'Ingevoerd door' in (blok 2)."
        Exit Sub
    End If
    Set lo = Tabel("tblBedrijven")
    If Not IsError(Application.Match(W("in_k_naam"), lo.ListColumns("Bedrijfsnaam").DataBodyRange, 0)) Then
        If MsgBox("Er bestaat al een bedrijf met deze naam." & vbCrLf & "Toch een NIEUW bedrijf toevoegen?" & vbCrLf & vbCrLf & "Kies Nee als het om hetzelfde bedrijf gaat en gebruik blok 1 om gegevens aan te passen.", vbYesNo + vbQuestion, "Bestaat al") = vbNo Then Exit Sub
    End If

    Application.ScreenUpdating = False
    nr = Application.WorksheetFunction.Max(lo.ListColumns("Klantnummer").DataBodyRange) + 1
    rij = NieuweRij(lo)
    Zet lo, rij, "Klantnummer", nr
    ZetVeld lo, rij, "Bedrijfsnaam", "in_k_naam"
    ZetVeld lo, rij, "Rechtsvorm", "in_k_rechtsvorm"
    ZetVeld lo, rij, "Type", "in_k_type"
    ZetVeld lo, rij, "Hoofdgewas", "in_k_gewas"
    If W("in_k_status") = "" Then Zet lo, rij, "Status", "Actief" Else ZetVeld lo, rij, "Status", "in_k_status"
    ZetVeld lo, rij, "Telefoon", "in_k_tel"
    ZetVeld lo, rij, "E-mail algemeen", "in_k_email"
    ZetVeld lo, rij, "Adres", "in_k_adres"
    ZetVeld lo, rij, "Postcode", "in_k_postcode"
    ZetVeld lo, rij, "Plaats", "in_k_plaats"
    ZetVeld lo, rij, "Land", "in_k_land"
    ZetVeld lo, rij, "Intern contact", "in_k_medewerker"
    Zet lo, rij, "Laatst gewijzigd", Date
    ZetVeld lo, rij, "Gewijzigd door", "in_k_medewerker"

    If W("in_k_voornaam") <> "" Or W("in_k_achternaam") <> "" Then
        Set lo2 = Tabel("tblContactpersonen")
        r2 = NieuweRij(lo2)
        Zet lo2, r2, "Klantnummer", nr
        Zet lo2, r2, "Hoofdcontact", "Ja"
        ZetVeld lo2, r2, "Aanhef", "in_k_aanhef"
        ZetVeld lo2, r2, "Voornaam", "in_k_voornaam"
        ZetVeld lo2, r2, "Tussenvoegsel", "in_k_tussen"
        ZetVeld lo2, r2, "Achternaam", "in_k_achternaam"
        ZetVeld lo2, r2, "Functie", "in_k_functie"
        ZetVeld lo2, r2, "Mobiel", "in_k_mobiel"
        ZetVeld lo2, r2, "E-mail", "in_k_pemail"
        If W("in_k_nieuwsbrief") = "" Then Zet lo2, r2, "Nieuwsbrief (toestemming)", "Nee" Else ZetVeld lo2, r2, "Nieuwsbrief (toestemming)", "in_k_nieuwsbrief"
        Zet lo2, r2, "Status", "Actief"
    End If

    LeegMaken "in_k_"
    Klaar "Nieuwe klant opgeslagen met klantnummer " & nr & "."
End Sub

' ---------- 3. Contactpersoon toevoegen of wijzigen ----------
Private Sub ContactpersoonOpslaan()
    Dim lo As ListObject, r2 As Long, nr As Variant, i As Long, nieuw As Boolean

    If W("in_p_klant") = "" Then Fout "Kies eerst een klant (blok 3).": Exit Sub
    nr = Veld("in_p_klantnr").Value
    If CStr(nr) = "" Then Fout "Er is niet precies 1 klant gevonden. Typ meer letters of kies de naam uit het lijstje.": Exit Sub
    If W("in_p_medewerker") = "" Then Fout "Vul 'Ingevoerd door' in.": Exit Sub

    Set lo = Tabel("tblContactpersonen")
    If W("in_p_bestaand") <> "" Then
        If CStr(Veld("in_p_rij").Value) = "" Then Fout "Er is niet precies 1 persoon gevonden bij deze klant. Typ meer letters van de naam.": Exit Sub
        r2 = CLng(Veld("in_p_rij").Value)
        nieuw = False
    Else
        If W("in_p_achternaam") = "" Then Fout "Vul bij een nieuwe persoon minimaal de Achternaam in.": Exit Sub
        nieuw = True
    End If

    Application.ScreenUpdating = False
    ' nieuwe hoofdcontactpersoon? dan de anderen bij dit bedrijf op Nee
    If W("in_p_hoofd") = "Ja" And lo.ListRows.Count > 0 Then
        For i = 1 To lo.ListRows.Count
            If CStr(lo.DataBodyRange.Cells(i, lo.ListColumns("Klantnummer").Index).Value) = CStr(nr) Then
                Zet lo, i, "Hoofdcontact", "Nee"
            End If
        Next i
    End If
    If nieuw Then
        r2 = NieuweRij(lo)
        Zet lo, r2, "Klantnummer", nr
        Zet lo, r2, "Hoofdcontact", "Nee"
        Zet lo, r2, "Nieuwsbrief (toestemming)", "Nee"
        Zet lo, r2, "Status", "Actief"
    End If
    ZetVeld lo, r2, "Hoofdcontact", "in_p_hoofd"
    ZetVeld lo, r2, "Aanhef", "in_p_aanhef"
    ZetVeld lo, r2, "Voornaam", "in_p_voornaam"
    ZetVeld lo, r2, "Tussenvoegsel", "in_p_tussen"
    ZetVeld lo, r2, "Achternaam", "in_p_achternaam"
    ZetVeld lo, r2, "Functie", "in_p_functie"
    ZetVeld lo, r2, "Mobiel", "in_p_mobiel"
    ZetVeld lo, r2, "Telefoon direct", "in_p_tel"
    ZetVeld lo, r2, "E-mail", "in_p_email"
    ZetVeld lo, r2, "Nieuwsbrief (toestemming)", "in_p_nieuwsbrief"
    ZetVeld lo, r2, "Status", "in_p_status"

    Set lo = Tabel("tblBedrijven")
    If KlantRij(nr) > 0 Then
        Zet lo, KlantRij(nr), "Laatst gewijzigd", Date
        ZetVeld lo, KlantRij(nr), "Gewijzigd door", "in_p_medewerker"
    End If

    LeegMaken "in_p_"
    If nieuw Then
        Klaar "Nieuwe contactpersoon opgeslagen bij klantnummer " & nr & "."
    Else
        Klaar "De gegevens van de contactpersoon zijn bijgewerkt."
    End If
End Sub

' ---------- Hulp: tijd lezen (09:30, 9.30 of 9) ----------
Private Function LeesTijd(ByVal veldnaam As String, ByRef t As Variant) As Boolean
    Dim v As Variant, s As String
    t = Empty
    LeesTijd = True
    v = Veld(veldnaam).Value2
    If IsEmpty(v) Then Exit Function
    If VarType(v) = vbDouble Then
        If v >= 0 And v < 1 Then t = v: Exit Function
        If v >= 1 And v <= 24 And v = Int(v) Then t = v / 24: Exit Function
        LeesTijd = False
        Exit Function
    End If
    s = Replace(Trim(CStr(v)), ".", ":")
    If s = "" Then Exit Function
    On Error Resume Next
    t = CDbl(TimeValue(s))
    If Err.Number <> 0 Then LeesTijd = False: t = Empty
    On Error GoTo 0
End Function

' ---------- 4. Nieuwe activiteit ----------
Private Sub ActiviteitOpslaan()
    Dim lo As ListObject, rij As Long, b As Variant, e As Variant, t1 As Variant, t2 As Variant, naam As String

    naam = W("in_a_naam")
    If naam = "" Then Fout "Vul de naam van de activiteit in (blok 4).": Exit Sub
    If W("in_a_begin") = "" Then Fout "Vul de begindatum in (blok 4).": Exit Sub
    If Not IsDate(Veld("in_a_begin").Value) Then Fout "De begindatum klopt niet. Schrijf bijvoorbeeld 11-02-2027.": Exit Sub
    b = CDate(Veld("in_a_begin").Value)
    e = Empty
    If W("in_a_eind") <> "" Then
        If Not IsDate(Veld("in_a_eind").Value) Then Fout "De einddatum klopt niet. Schrijf bijvoorbeeld 12-02-2027.": Exit Sub
        e = CDate(Veld("in_a_eind").Value)
        If e < b Then Fout "De einddatum ligt voor de begindatum.": Exit Sub
    End If
    If Not LeesTijd("in_a_begintijd", t1) Then Fout "De begintijd klopt niet. Schrijf bijvoorbeeld 09:30.": Exit Sub
    If Not LeesTijd("in_a_eindtijd", t2) Then Fout "De eindtijd klopt niet. Schrijf bijvoorbeeld 16:00.": Exit Sub
    If Not IsEmpty(t1) And Not IsEmpty(t2) Then
        If t2 <= t1 Then Fout "De eindtijd ligt voor de begintijd.": Exit Sub
    End If
    Set lo = Tabel("tblActiviteitenlijst")
    If Not IsError(Application.Match(naam, lo.ListColumns("Naam").DataBodyRange, 0)) Then
        Fout "Er bestaat al een activiteit met deze naam. Maak de naam uniek, bijvoorbeeld met het jaartal."
        Exit Sub
    End If

    Application.ScreenUpdating = False
    rij = NieuweRij(lo)
    Zet lo, rij, "Naam", naam
    If W("in_a_soort") = "" Then Zet lo, rij, "Soort", "Evenement" Else ZetVeld lo, rij, "Soort", "in_a_soort"
    Zet lo, rij, "Begindatum", b
    If Not IsEmpty(e) Then Zet lo, rij, "Einddatum", e
    If Not IsEmpty(t1) Then Zet lo, rij, "Begintijd", t1
    If Not IsEmpty(t2) Then Zet lo, rij, "Eindtijd", t2
    ZetVeld lo, rij, "Locatie", "in_a_locatie"
    ZetVeld lo, rij, "Opmerking", "in_a_opmerking"

    LeegMaken "in_a_"
    ' blok 5 alvast klaarzetten om klanten aan te melden
    LeegMaken "in_d_"
    Veld("in_d_activiteit").Value = naam
    ThisWorkbook.Worksheets("Activiteitenkaart").Range("B31").Value = naam
    Klaar "De activiteit is opgeslagen. Je ziet hem op het tabblad Activiteitenkaart." & vbCrLf & "In blok 5 staat hij al klaar om klanten aan te melden."
End Sub

' ---------- 5. Klant aanmelden voor een activiteit ----------
Private Sub DeelnemerOpslaan()
    Dim lo As ListObject, la As ListObject, nr As Variant, ar As Variant, rij As Long, i As Long
    Dim naam As String, so As Variant, b As Variant, e As Variant

    If W("in_d_klant") = "" Then Fout "Kies eerst een klant (blok 5).": Exit Sub
    nr = Veld("in_d_klantnr").Value
    If CStr(nr) = "" Then Fout "Er is niet precies 1 klant gevonden. Typ meer letters of kies de naam uit het lijstje.": Exit Sub
    If W("in_d_activiteit") = "" Then Fout "Kies de activiteit (blok 5).": Exit Sub
    ar = Veld("in_d_actrij").Value
    If CStr(ar) = "" Then Fout "Deze activiteit is niet gevonden. Kies hem uit het lijstje, of voeg hem eerst toe in blok 4.": Exit Sub

    Set la = Tabel("tblActiviteitenlijst")
    naam = CStr(la.DataBodyRange.Cells(CLng(ar), la.ListColumns("Naam").Index).Value)
    so = la.DataBodyRange.Cells(CLng(ar), la.ListColumns("Soort").Index).Value
    b = la.DataBodyRange.Cells(CLng(ar), la.ListColumns("Begindatum").Index).Value
    e = la.DataBodyRange.Cells(CLng(ar), la.ListColumns("Einddatum").Index).Value

    Set lo = Tabel("tblActiviteiten")
    For i = 1 To lo.ListRows.Count
        If CStr(lo.DataBodyRange.Cells(i, lo.ListColumns("Klantnummer").Index).Value) = CStr(nr) And CStr(lo.DataBodyRange.Cells(i, lo.ListColumns("Activiteit").Index).Value) = naam Then
            Fout "Deze klant is al aangemeld voor " & naam & "."
            Exit Sub
        End If
    Next i

    Application.ScreenUpdating = False
    rij = NieuweRij(lo)
    Zet lo, rij, "Klantnummer", nr
    If CStr(so) = "" Then Zet lo, rij, "Soort", "Evenement" Else Zet lo, rij, "Soort", so
    Zet lo, rij, "Activiteit", naam
    If Not IsEmpty(b) Then Zet lo, rij, "Startdatum", b
    If Not IsEmpty(e) Then Zet lo, rij, "Einddatum / opgezegd per", e
    If W("in_d_rol") = "" Then Zet lo, rij, "Rol", "Deelnemer" Else ZetVeld lo, rij, "Rol", "in_d_rol"
    ZetVeld lo, rij, "Opmerking", "in_d_opmerking"

    ' activiteit en rol laten staan, zodat je meteen de volgende klant kunt aanmelden
    Veld("in_d_klant").ClearContents
    Veld("in_d_opmerking").ClearContents
    Klaar "De klant is aangemeld voor " & naam & "." & vbCrLf & "De activiteit blijft ingevuld, zodat je meteen de volgende klant kunt aanmelden."
End Sub
