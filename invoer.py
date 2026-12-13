"""Tabblad Invoer: formulieren voor gesprek, klant, contactpersoon, activiteit en aanmelding."""
from openpyxl.worksheet.hyperlink import Hyperlink
from openpyxl.styles import Protection, Border, Side, Alignment, Font, PatternFill
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from helpers import H


def build(wb):
    I = wb.create_sheet("Invoer")
    YEL = PatternFill("solid", fgColor="FFF2CC")
    GRN = PatternFill("solid", fgColor="70AD47")
    HDR = PatternFill("solid", fgColor="1F4E78")
    thin = Side(style="thin", color="BF8F00")
    BOX = Border(left=thin, right=thin, top=thin, bottom=thin)
    I.column_dimensions["A"].width = 3
    I.column_dimensions["B"].width = 40
    I.column_dimensions["C"].width = 42
    I.column_dimensions["D"].width = 60
    I.column_dimensions["F"].width = 10
    I.column_dimensions["F"].hidden = True
    I["B1"] = "Invoer: gesprek vastleggen, klant, contactpersoon of activiteit toevoegen"; I["B1"].font = H
    I["B2"] = "Vul de gele vakjes in en klik op de groene knop. Vakjes met * zijn verplicht. Activiteiten (blok 4 en 5) staan verder naar beneden."
    I["B2"].font = Font(italic=True, color="595959")

    def name(nm, ref):
        wb.defined_names[nm] = DefinedName(nm, attr_text=f"Invoer!${ref[0]}${ref[1:]}")

    def header(row, text):
        for col in "BCD":
            I[f"{col}{row}"].fill = HDR
        I[f"B{row}"] = text
        I[f"B{row}"].font = Font(bold=True, color="FFFFFF", size=12)

    def sub(row, text):
        I[f"B{row}"] = text
        I[f"B{row}"].font = Font(bold=True, italic=True, color="1F4E78")

    def veld(row, label, nm, lijst=None, fmt=None, hoog=False, hulp=None, vrij=False):
        I[f"B{row}"] = label
        c = I[f"C{row}"]
        c.fill = YEL
        c.border = BOX
        c.protection = Protection(locked=False)
        c.alignment = Alignment(wrap_text=True, vertical="top")
        if fmt:
            c.number_format = fmt
        if hoog:
            I.row_dimensions[row].height = 48
        name(nm, f"C{row}")
        if lijst:
            d = DataValidation(type="list", formula1=lijst, allow_blank=True, showErrorMessage=not vrij,
                               errorTitle="Kies uit de lijst", error="Kies een waarde uit het lijstje.")
            I.add_data_validation(d)
            d.add(f"C{row}")
        if hulp:
            I[f"D{row}"] = hulp
            I[f"D{row}"].font = Font(italic=True, color="7F7F7F")

    def knop(row, text, nm):
        c = I[f"C{row}"]
        c.value = text
        c.fill = GRN
        c.font = Font(bold=True, color="FFFFFF", size=12)
        c.alignment = Alignment(horizontal="center", vertical="center")
        c.hyperlink = Hyperlink(ref=f"C{row}", location=f"'Invoer'!C{row}", display=text)
        I.row_dimensions[row].height = 26
        name(nm, f"C{row}")

    def klantzoeker(row, nm_in, nm_nr):
        # helper: klantnummer bij exacte naam, of bij precies één gedeeltelijke treffer
        cin = f"C{row}"
        I[f"F{row}"] = (f'=IF({cin}="","",IFERROR(INDEX(tblBedrijven[Klantnummer],MATCH({cin},tblBedrijven[Bedrijfsnaam],0)),'
                        f'IF(COUNTIF(tblBedrijven[Bedrijfsnaam],"*"&{cin}&"*")=1,INDEX(tblBedrijven[Klantnummer],MATCH("*"&{cin}&"*",tblBedrijven[Bedrijfsnaam],0)),"")))')
        name(nm_nr, f"F{row}")
        I[f"D{row}"] = (f'=IF({cin}="","",IF(F{row}<>"","Gevonden: "&INDEX(tblBedrijven[Bedrijfsnaam],MATCH(F{row},tblBedrijven[Klantnummer],0))&" (klantnummer "&F{row}&")",'
                        f'COUNTIF(tblBedrijven[Bedrijfsnaam],"*"&{cin}&"*")&" bedrijven gevonden: typ meer letters of kies uit het lijstje"))')
        I[f"D{row}"].font = Font(bold=True, color="375623")

    wb.defined_names["lst_bedrijven"] = DefinedName("lst_bedrijven", attr_text="tblBedrijven[Bedrijfsnaam]")

    # Alles leegmaken
    knop(3, "Alles leegmaken", "btn_leeg")
    I["C3"].fill = PatternFill("solid", fgColor="A6A6A6")

    # 1. Gesprek
    header(5, "1. Gesprek of notitie vastleggen")
    veld(6, "Klant * (typ een deel van de naam of kies)", "in_g_klant", "lst_bedrijven", vrij=True)
    klantzoeker(6, "in_g_klant", "in_g_klantnr")
    I["D7"] = '=IF(in_g_klantnr="","","Telefoon: "&INDEX(tblBedrijven[Telefoon],MATCH(in_g_klantnr,tblBedrijven[Klantnummer],0))&"   |   Open acties: "&COUNTIFS(tblContact[Klantnummer],in_g_klantnr,tblContact[Afgerond],"Nee"))'
    I["D7"].font = Font(color="595959")
    veld(8, "Met wie gesproken (contactpersoon)", "in_g_persoon")
    veld(9, "Soort gesprek", "in_g_soort", "lijst_Contactsoort")
    veld(10, "Medewerker *", "in_g_medewerker", "lijst_Intern")
    veld(11, "Wat is er besproken? *", "in_g_besproken", hoog=True)
    veld(12, "Wat moet er nog gebeuren?", "in_g_vervolg", hulp="Leeg laten als er niets meer hoeft te gebeuren.")
    veld(13, "Vóór welke datum?", "in_g_actievoor", fmt="DD-MM-YYYY", hulp="Bijv. 24-11-2026. Op die datum kleurt de actie oranje/rood.")
    veld(14, "Eerdere open acties van deze klant afronden?", "in_g_afronden", "lijst_JaNee", hulp="Ja = alle open acties van deze klant worden op Afgerond gezet.")
    sub(15, "Klantgegevens veranderd? Vul alleen in wat nieuw is:")
    veld(16, "Nieuw telefoonnummer bedrijf", "in_g_tel", fmt="@")
    veld(17, "Nieuw adres", "in_g_adres")
    veld(18, "Nieuwe postcode", "in_g_postcode", fmt="@")
    veld(19, "Nieuwe plaats", "in_g_plaats")
    veld(20, "Nieuwe status", "in_g_status", "lijst_Status", hulp="Bijv. Gestopt of Adres onjuist.")
    knop(21, "✔  GESPREK OPSLAAN", "btn_gesprek")

    # 2. Nieuwe klant
    header(24, "2. Nieuwe klant toevoegen")
    veld(25, "Bedrijfsnaam *", "in_k_naam")
    I["D25"] = '=IF(in_k_naam="","",IF(COUNTIF(tblBedrijven[Bedrijfsnaam],in_k_naam)>0,"Let op: dit bedrijf bestaat al! Gebruik dan blok 1.",""))'
    I["D25"].font = Font(bold=True, color="C00000")
    veld(26, "Type", "in_k_type", "lijst_Type")
    veld(27, "Hoofdgewas", "in_k_gewas", "lijst_Gewas")
    veld(28, "Rechtsvorm", "in_k_rechtsvorm", "lijst_Rechtsvorm")
    veld(29, "Adres", "in_k_adres")
    veld(30, "Postcode", "in_k_postcode", fmt="@")
    veld(31, "Plaats *", "in_k_plaats")
    veld(32, "Land", "in_k_land", "lijst_Land")
    veld(33, "Telefoon bedrijf", "in_k_tel", fmt="@", hulp="Bijv. 0228-123456")
    veld(34, "E-mail bedrijf", "in_k_email")
    veld(35, "Status", "in_k_status", "lijst_Status", hulp="Leeg = Actief")
    sub(36, "Contactpersoon (mag ook later via blok 3):")
    veld(37, "Aanhef", "in_k_aanhef", "lijst_Aanhef")
    veld(38, "Voornaam", "in_k_voornaam")
    veld(39, "Tussenvoegsel", "in_k_tussen")
    veld(40, "Achternaam", "in_k_achternaam")
    veld(41, "Functie", "in_k_functie")
    veld(42, "Mobiel", "in_k_mobiel", fmt="@", hulp="Bijv. 06-12345678")
    veld(43, "E-mail persoon", "in_k_pemail")
    veld(44, "Toestemming nieuwsbrief?", "in_k_nieuwsbrief", "lijst_JaNee", hulp="Leeg = Nee")
    veld(45, "Ingevoerd door *", "in_k_medewerker", "lijst_Intern")
    knop(46, "✔  NIEUWE KLANT OPSLAAN", "btn_klant")

    # 3. Contactpersoon toevoegen of wijzigen
    header(49, "3. Contactpersoon toevoegen of wijzigen")
    veld(50, "Klant * (typ een deel van de naam of kies)", "in_p_klant", "lst_bedrijven", vrij=True)
    klantzoeker(50, "in_p_klant", "in_p_klantnr")
    veld(51, "Bestaande persoon wijzigen? Typ (een deel van) de naam", "in_p_bestaand")
    I["F51"] = ('=IF(OR(in_p_bestaand="",in_p_klantnr=""),"",IF(SUMPRODUCT((tblContactpersonen[Klantnummer]=in_p_klantnr)*ISNUMBER(SEARCH(in_p_bestaand,'
                'tblContactpersonen[Voornaam]&" "&tblContactpersonen[Tussenvoegsel]&" "&tblContactpersonen[Achternaam])))=1,'
                'MATCH(1,INDEX((tblContactpersonen[Klantnummer]=in_p_klantnr)*ISNUMBER(SEARCH(in_p_bestaand,tblContactpersonen[Voornaam]&" "&tblContactpersonen[Tussenvoegsel]&" "&tblContactpersonen[Achternaam])),0),0),""))')
    name("in_p_rij", "F51")
    I["D51"] = ('=IF(in_p_klantnr="","",IF(in_p_bestaand="","Leeg laten = nieuwe persoon toevoegen. Personen bij deze klant: "&SUMPRODUCT(--(tblContactpersonen[Klantnummer]=in_p_klantnr)),'
                'IF(in_p_rij<>"","Wijzigen: "&TRIM(INDEX(tblContactpersonen[Voornaam],in_p_rij)&" "&INDEX(tblContactpersonen[Tussenvoegsel],in_p_rij)&" "&INDEX(tblContactpersonen[Achternaam],in_p_rij))'
                '&"  (mobiel nu: "&INDEX(tblContactpersonen[Mobiel],in_p_rij)&")","Niet precies 1 persoon gevonden: typ meer letters")))')
    I["D51"].font = Font(bold=True, color="375623")
    sub(52, "Vul in wat nieuw is (bij wijzigen: alleen wat verandert):")
    veld(53, "Aanhef", "in_p_aanhef", "lijst_Aanhef")
    veld(54, "Voornaam", "in_p_voornaam")
    veld(55, "Tussenvoegsel", "in_p_tussen")
    veld(56, "Achternaam * (bij nieuwe persoon)", "in_p_achternaam")
    veld(57, "Functie", "in_p_functie")
    veld(58, "Mobiel", "in_p_mobiel", fmt="@", hulp="Bijv. 06-12345678")
    veld(59, "Telefoon direct", "in_p_tel", fmt="@")
    veld(60, "E-mail", "in_p_email")
    veld(61, "Toestemming nieuwsbrief?", "in_p_nieuwsbrief", "lijst_JaNee", hulp="Nieuwe persoon: leeg = Nee")
    veld(62, "Hoofdcontact?", "in_p_hoofd", "lijst_JaNee", hulp="Ja = deze persoon komt in Zoeken en Snel overzicht.")
    veld(63, "Werkt hier nog?", "in_p_status", "lijst_Persoonstatus", hulp="Kies Vertrokken als de persoon er niet meer werkt.")
    veld(64, "Ingevoerd door *", "in_p_medewerker", "lijst_Intern")
    knop(65, "✔  CONTACTPERSOON OPSLAAN", "btn_persoon")

    # 4. Nieuwe activiteit
    header(68, "4. Nieuwe activiteit toevoegen (bijv. open dag, cursus of vergadering)")
    veld(69, "Naam van de activiteit *", "in_a_naam")
    I["D69"] = '=IF(in_a_naam="","Maak de naam uniek, bijv. met het jaartal: Peendag 2027",IF(COUNTIF(tblActiviteitenlijst[Naam],in_a_naam)>0,"Let op: deze naam bestaat al!",""))'
    I["D69"].font = Font(italic=True, color="C00000")
    veld(70, "Soort", "in_a_soort", "lijst_Soort")
    veld(71, "Begindatum *", "in_a_begin", fmt="DD-MM-YYYY", hulp="Bijv. 11-02-2027")
    veld(72, "Einddatum", "in_a_eind", fmt="DD-MM-YYYY", hulp="Alleen invullen als de activiteit meer dan één dag duurt.")
    veld(73, "Begintijd", "in_a_begintijd", fmt="hh:mm", hulp="Bijv. 09:30")
    veld(74, "Eindtijd", "in_a_eindtijd", fmt="hh:mm", hulp="Bijv. 16:00")
    veld(75, "Locatie (naam en plaats)", "in_a_locatie", hulp="Bijv. Zalencentrum De Schakel, Emmeloord")
    veld(76, "Opmerking", "in_a_opmerking")
    knop(77, "✔  ACTIVITEIT OPSLAAN", "btn_activiteit")

    # 5. Klant aanmelden
    header(80, "5. Klant aanmelden voor een activiteit")
    veld(81, "Klant * (typ een deel van de naam of kies)", "in_d_klant", "lst_bedrijven", vrij=True)
    klantzoeker(81, "in_d_klant", "in_d_klantnr")
    veld(82, "Activiteit * (typ een deel van de naam of kies)", "in_d_activiteit", "lst_activiteiten", vrij=True)
    I["F82"] = ('=IF(in_d_activiteit="","",IFERROR(MATCH(in_d_activiteit,tblActiviteitenlijst[Naam],0),'
                'IF(COUNTIF(tblActiviteitenlijst[Naam],"*"&in_d_activiteit&"*")=1,MATCH("*"&in_d_activiteit&"*",tblActiviteitenlijst[Naam],0),"")))')
    name("in_d_actrij", "F82")
    I["D82"] = ('=IF(in_d_activiteit="","",IF(in_d_actrij<>"","Gevonden: "&INDEX(tblActiviteitenlijst[Naam],in_d_actrij)&"  |  "&INDEX(tblActiviteitenlijst[Locatie],in_d_actrij)'
                '&"  |  al aangemeld: "&INDEX(tblActiviteitenlijst[Aantal deelnemers (auto)],in_d_actrij),'
                'COUNTIF(tblActiviteitenlijst[Naam],"*"&in_d_activiteit&"*")&" activiteiten gevonden: typ meer letters of kies uit het lijstje"))')
    I["D82"].font = Font(bold=True, color="375623")
    veld(83, "Rol", "in_d_rol", "lijst_Rol", hulp="Bijv. Deelnemer of Standhouder")
    veld(84, "Opmerking", "in_d_opmerking", hulp="Bijv. komt met 2 personen")
    knop(85, "✔  KLANT AANMELDEN", "btn_deelnemer")

    I["C32"] = "Nederland"
    I["C14"] = "Nee"
    I["C70"] = "Evenement"
    I["C83"] = "Deelnemer"
    I["B87"] = "De knoppen werken pas nadat de invoercode eenmalig is geïnstalleerd (zie installatie-invoerknoppen.md)."
    I["B87"].font = Font(italic=True, color="7F7F7F")
    I.freeze_panes = "A5"
    I.protection.sheet = True
    I.sheet_properties.tabColor = "70AD47"
    I.sheet_view.selection[0].activeCell = "C6"; I.sheet_view.selection[0].sqref = "C6"
