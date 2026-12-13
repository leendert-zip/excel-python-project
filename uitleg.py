"""Tabblad Uitleg: instructiepagina voor gebruikers en beheerders."""
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.hyperlink import Hyperlink as _HL
from openpyxl.workbook.defined_name import DefinedName
from helpers import H, B, TITELTOEVOEGING


def build(wb):
    u = wb.active
    u.title = "Uitleg"
    TITEL = "Klantenbestand Vollegrondsgroente.net" + TITELTOEVOEGING
    T = [
        (TITEL, H), ("", None),
        ("Dagelijks gebruik: je hebt alleen deze tabbladen nodig", Font(bold=True, size=12, color="1F4E78")),
        ("ZOEKEN  -  Typ een naam of plaats in het gele vak. Je ziet telefoon, contactpersoon, e-mail en het laatste gesprek.", None),
        ("              Klik op '+ Notitie' voor een nieuw gesprek, op '✔ Afronden' als een actie klaar is, of op 'Klantkaart': alle gegevens en ALLE gesprekken van die klant.", None),
        ("TE DOEN  -  Alle acties die nog open staan. Rood = te laat, oranje = deze week. Klaar? Klik op '✔ Afronden'.", None),
        ("ACTIVITEITENKAART  -  Zoek activiteiten tussen twee datums. Klik op 'Bekijk' voor datum, tijd, locatie en alle deelnemers.", None),
        ("INVOER  -  Gesprek, klant, contactpersoon of activiteit toevoegen, of een klant aanmelden. Vul de gele vakjes in en klik op de groene knop.", None), ("", None),
        ("Drie afspraken", Font(bold=True, size=12, color="1F4E78")),
        ("1. Laptop zonder internet? Alleen KIJKEN. Schrijf notities op en voer ze in zodra je weer internet hebt.", None),
        ("2. Klaar met invoeren? Sluit het bestand. Zolang jij het open hebt, kunnen collega's niets invoeren.", None),
        ("3. Een fout na een groene knop kun je niet met Ctrl+Z terugdraaien. Vraag de beheerder om het te herstellen.", None), ("", None),
        ("", None), ("", None),  # plek voor beheerknoppen (rij 15 en 16)
        ("", None),
        ("Voor de beheerder", Font(bold=True, size=12, color="7F7F7F")),
        ("Via de knop hierboven worden alle tabbladen zichtbaar: Bedrijven, Contactpersonen, Contactmomenten, Gewassen, Activiteiten (wie doet mee), Activiteitenlijst (datum, tijd, locatie), Snel overzicht, Cijfers, Archief en Lijsten.", None),
        ("Verander de kolomnamen in de tabellen niet en verwijder geen tabbladen: de knoppen zoeken de kolommen op naam.", None),
        ("Grijze kolommen in de tabellen vullen zich automatisch. Niet in typen.", None),
        ("Nieuwe keuze in een lijstje (medewerker, gewas, soort gesprek, soort activiteit)? Tabblad Lijsten: typ hem direct onder de laatste waarde in de juiste kolom.", None),
        ("Fout herstellen: toon alle tabbladen, zoek de rij in de juiste tabel en pas hem aan. Een klant of persoon nooit verwijderen: zet Status op Gestopt of Vertrokken.", None),
        ("Cijfers: aantal klanten per status en gewas, open acties en ontbrekende gegevens (handig bij opschonen).", None),
        ("Bewaar elke maand een reservekopie van het bestand (Bestand > Een kopie opslaan, met de datum in de naam).", None), ("", None),
        ("Afspraken voor het invullen", B),
        ("Telefoon: 0228-123456 of 06-12345678, één nummer per vakje. Postcode: 1234 AB. Plaats gewoon schrijven, niet in hoofdletters. Datum: 24-11-2026.", None), ("", None),
        ("Privacy", B),
        ("Zzp'ers hebben alleen leesrechten (ingesteld in Nomadesk). Zet nooit bankrekeningnummers, BSN, wachtwoorden of geboortedata in dit bestand.", None),
        ("Schrijf bij notities alleen zakelijke informatie, geen meningen over personen.", None),
    ]
    for i, (t, f) in enumerate(T, 1):
        c = u.cell(i, 1, t)
        if f:
            c.font = f
    u.column_dimensions["A"].width = 150

    def _uknop(row, text, nm, kleur):
        c = u.cell(row, 1, text)
        c.fill = PatternFill("solid", fgColor=kleur)
        c.font = Font(bold=True, color="FFFFFF")
        c.hyperlink = _HL(ref=f"A{row}", location=f"'Uitleg'!A{row}", display=text)
        wb.defined_names[nm] = DefinedName(nm, attr_text=f"Uitleg!$A${row}")

    _uknop(15, "Beheer: alle tabbladen tonen", "btn_toon", "7F7F7F")
    _uknop(16, "Beheer: tabbladen weer verbergen", "btn_verberg", "A6A6A6")
