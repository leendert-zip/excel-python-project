#!/usr/bin/env python3
"""Hoofdscript: oud klantenbestand omzetten naar een nieuw Excel-klantenbestand.

Gebruik: python main.py <oud-bestand.xlsx> <nieuw-bestand.xlsx>
"""
import argparse
import sys
from datetime import date

from openpyxl import Workbook
from openpyxl.worksheet.table import Table, TableStyleInfo
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from openpyxl.formatting.rule import FormulaRule
from openpyxl.styles import Font, PatternFill

from helpers import (H, B, RED, ORANGE, gcl,
                     build_table, dv_list, hint, naam_lookup, link_formula,
                     TABLE_MAX_ROWS, SNEL_OVERZICHT_ROWS)
import uitleg
import zoeken
import klantkaart
import activiteiten
import invoer
from omzetten import convert

# ---------- Lijsten (keuzewaardes voor dropdowns) ----------
LISTS = {
    "Type": ["Teler", "Plantenkweker", "Afzet", "Toeleverancier", "Mechanisatie", "Advies", "Accountant", "Bank", "Verzekering", "Onderwijs", "Uitzendbureau", "Overig"],
    "Gewas": ["Aardbei", "Asperge", "Bloemkool", "Broccoli", "IJsbergsla", "Kool", "Sluitkool", "Spruiten", "Peen", "Prei", "Ui", "Witlof", "Pootaardappel", "Pioen", "Kleine gewassen", "Divers"],
    "Status": ["Actief", "Potentieel", "Gestopt", "Opgeheven", "Adres onjuist"],
    "Persoonstatus": ["Actief", "Vertrokken"],
    "Rechtsvorm": ["B.V.", "Maatschap", "VOF", "Eenmanszaak", "Stichting", "Coöperatie", "Overig"],
    "Aanhef": ["Dhr.", "Mevr.", "Fam.", "T.a.v. directie"],
    "Land": ["Nederland", "België", "Duitsland", "Overig"],
    "Intern": ["JB", "MB", "NB", "RH", "Nieuw"],
    "LTO": ["LTO Noord", "ZLTO", "LLTB", "Geen"],
    "Verzendwijze": ["Digitaal", "Post", "Beide"],
    "JaNee": ["Ja", "Nee"],
    "Contactsoort": ["Klant belde ons", "Wij belden klant", "E-mail", "Bezoek", "Overig"],
    "Soort": ["Evenement", "Vakblad/abonnement", "Lidmaatschap/pakket", "Cursus", "Advertentie", "Werkgroep", "Mailing", "Overig"],
    "Rol": ["Deelnemer", "Standhouder", "Adverteerder", "Sponsor", "Abonnee", "Lid", "Uitgenodigd", "Potentieel"],
    "Teelt": ["Vollegrond", "Glas", "Stellingen", "Opkweek", "Biologisch"],
}

# Kolommen van de beheertabellen: (header, width, formula, numfmt)
BCOLS = [("Klantnummer", 12, None, None), ("Bedrijfsnaam", 30, None, None), ("Rechtsvorm", 12, None, None), ("Type", 15, None, None),
         ("Hoofdgewas", 14, None, None), ("Status", 13, None, None), ("Telefoon", 15, None, "@"), ("E-mail algemeen", 24, None, None),
         ("Adres", 22, None, None), ("Postcode", 10, None, "@"), ("Plaats", 18, None, None), ("Land", 11, None, None),
         ("KvK-nummer", 12, None, "@"), ("LTO-organisatie", 15, None, None), ("LTO-afdeling", 16, None, None), ("LTO-nummer", 12, None, "@"),
         ("Intern contact", 13, None, None), ("Verzendwijze", 13, None, None), ("Bron", 20, None, None),
         ("Oud klantnummer", 13, None, "@"), ("Laatst gewijzigd", 15, None, "DD-MM-YYYY"), ("Gewijzigd door", 13, None, None),
         ("Aantal contactpersonen (auto)", 14, 'COUNTIF(tblContactpersonen[Klantnummer],tblBedrijven[[#This Row],[Klantnummer]])', "0"),
         ("Laatste contact (auto)", 15, 'IF(SUMPRODUCT(MAX((tblContact[Klantnummer]=tblBedrijven[[#This Row],[Klantnummer]])*tblContact[Datum]))=0,"",SUMPRODUCT(MAX((tblContact[Klantnummer]=tblBedrijven[[#This Row],[Klantnummer]])*tblContact[Datum])))', "DD-MM-YYYY"),
         ("Opmerkingen", 32, None, None)]

CCOLS = [("Klantnummer", 12, None, None), ("Bedrijfsnaam (auto)", 30, naam_lookup("tblContactpersonen"), None),
         ("Hoofdcontact", 12, None, None), ("Aanhef", 9, None, None), ("Voornaam", 12, None, None), ("Tussenvoegsel", 12, None, None),
         ("Achternaam", 14, None, None), ("Functie", 15, None, None), ("Mobiel", 14, None, "@"), ("Telefoon direct", 15, None, "@"),
         ("E-mail", 26, None, None), ("Nieuwsbrief (toestemming)", 14, None, None), ("Status", 11, None, None),
         ("Opmerkingen", 28, None, None), ("Open bedrijf", 13, link_formula("tblContactpersonen"), None)]

MCOLS = [("Datum", 12, None, "DD-MM-YYYY"), ("Klantnummer", 12, None, None), ("Bedrijfsnaam (auto)", 30, naam_lookup("tblContact"), None),
         ("Contactpersoon", 18, None, None), ("Soort", 17, None, None), ("Medewerker", 12, None, None), ("Onderwerp / samenvatting", 36, None, None),
         ("Vervolgactie", 24, None, None), ("Actie vóór", 12, None, "DD-MM-YYYY"), ("Afgerond", 10, None, None),
         ("Open bedrijf", 13, link_formula("tblContact"), None)]

GCOLS = [("Klantnummer", 12, None, None), ("Bedrijfsnaam (auto)", 30, naam_lookup("tblGewassen"), None), ("Gewas", 16, None, None),
         ("Areaal (ha)", 12, None, None), ("Teelt", 14, None, None), ("Opmerking", 28, None, None)]

ACOLS = [("Klantnummer", 12, None, None), ("Bedrijfsnaam (auto)", 30, naam_lookup("tblActiviteiten"), None), ("Soort", 20, None, None),
         ("Activiteit", 34, None, None), ("Startdatum", 12, None, "DD-MM-YYYY"), ("Einddatum / opgezegd per", 16, None, "DD-MM-YYYY"),
         ("Rol", 14, None, None), ("Opmerking", 28, None, None), ("Open bedrijf", 13, link_formula("tblActiviteiten"), None)]


def build_lijsten(wb):
    Lst = wb.create_sheet("Lijsten")
    for ci, (k, v) in enumerate(LISTS.items(), 1):
        Lst.cell(1, ci, k).font = B
        for ri, x in enumerate(v, 2):
            Lst.cell(ri, ci, x)
        col = gcl(ci)
        Lst.column_dimensions[col].width = 20
        wb.defined_names[f"lijst_{k}"] = DefinedName(f"lijst_{k}", attr_text=f"OFFSET(Lijsten!${col}$2,0,0,MAX(1,COUNTA(Lijsten!${col}$2:${col}$200)),1)")
    _n = len(LISTS) + 2
    Lst.cell(1, _n, "Nieuwe keuze toevoegen?").font = Font(bold=True, color="C00000")
    Lst.cell(2, _n, "Typ hem direct onder de laatste waarde in de juiste kolom (geen lege regel ertussen).")
    Lst.cell(3, _n, "Hij verschijnt meteen in de keuzelijstjes. Iets weghalen: alleen als het nergens meer gebruikt wordt.")
    Lst.cell(4, _n, "Typ precies zoals het in de lijst moet komen (hoofdletters tellen niet mee bij filteren, wel voor het oog).")
    Lst.column_dimensions[gcl(_n)].width = 95
    for _r in range(2, 60):
        for _c in range(1, len(LISTS) + 1):
            Lst.cell(_r, _c).fill = PatternFill("solid", fgColor="FFF2CC")
    Lst.sheet_properties.tabColor = "BF8F00"


def build_bedrijven(wb, bedrijven):
    Bd = wb.create_sheet("Bedrijven")
    bi = build_table(Bd, "tblBedrijven", BCOLS, bedrijven, "TableStyleMedium2", freeze="C2")
    Bd.conditional_formatting.add(f"A2:A{TABLE_MAX_ROWS}", FormulaRule(formula=[f'AND(A2<>"",COUNTIF($A$2:$A${TABLE_MAX_ROWS},A2)>1)'], fill=PatternFill("solid", fgColor="FF7C80"), font=Font(bold=True)))
    for h, l in [("Rechtsvorm", "Rechtsvorm"), ("Type", "Type"), ("Hoofdgewas", "Gewas"), ("Status", "Status"), ("Land", "Land"),
                 ("LTO-organisatie", "LTO"), ("Intern contact", "Intern"), ("Verzendwijze", "Verzendwijze"), ("Gewijzigd door", "Intern")]:
        dv_list(Bd, l, f"{bi[h]}2:{bi[h]}{TABLE_MAX_ROWS}")
    hint(Bd, f"A2:A{TABLE_MAX_ROWS}", "Klantnummer", "Uniek nummer per bedrijf. Nieuw bedrijf: volgende vrije nummer. Wordt rood als het nummer al bestaat.")
    hint(Bd, f"{bi['Telefoon']}2:{bi['Telefoon']}{TABLE_MAX_ROWS}", "Telefoonnummer", "Schrijf als 0228-123456. Eén nummer per cel.")
    hint(Bd, f"{bi['Postcode']}2:{bi['Postcode']}{TABLE_MAX_ROWS}", "Postcode", "Schrijf als 1234 AB. Buitenland: vul ook Land in.")
    Bd.sheet_properties.tabColor = "1F4E78"


def build_contactpersonen(wb, personen):
    Cp = wb.create_sheet("Contactpersonen")
    ci_ = build_table(Cp, "tblContactpersonen", CCOLS, personen, "TableStyleMedium9", freeze="C2")
    Cp.conditional_formatting.add(f"A2:A{TABLE_MAX_ROWS}", FormulaRule(formula=[f'AND(A2<>"",COUNTIF(Bedrijven!$A$2:$A${TABLE_MAX_ROWS},A2)=0)'], fill=PatternFill("solid", fgColor="FF7C80"), font=Font(bold=True)))
    for h, l in [("Hoofdcontact", "JaNee"), ("Aanhef", "Aanhef"), ("Nieuwsbrief (toestemming)", "JaNee"), ("Status", "Persoonstatus")]:
        dv_list(Cp, l, f"{ci_[h]}2:{ci_[h]}{TABLE_MAX_ROWS}")
    hint(Cp, f"A2:A{TABLE_MAX_ROWS}", "Klantnummer", "Vul het klantnummer van het bedrijf in (zie Bedrijven). Rood = dit bedrijf bestaat niet.")
    hint(Cp, f"{ci_['Mobiel']}2:{ci_['Telefoon direct']}{TABLE_MAX_ROWS}", "Telefoonnummer", "Schrijf als 06-12345678. Eén nummer per cel.")
    hint(Cp, f"{ci_['Hoofdcontact']}2:{ci_['Hoofdcontact']}{TABLE_MAX_ROWS}", "Hoofdcontact", "Eén persoon per bedrijf op Ja. Die staat in het Snel overzicht.")
    em = ci_["E-mail"]
    dve = DataValidation(type="custom", formula1=f'AND(ISNUMBER(SEARCH("@",{em}2)),ISERROR(SEARCH(";",{em}2)),ISERROR(SEARCH(" ",{em}2)))',
                         allow_blank=True, showErrorMessage=True, errorTitle="E-mailadres", error="Eén e-mailadres per cel, zonder spaties of puntkomma.",
                         showInputMessage=True, promptTitle="E-mail", prompt="Eén e-mailadres per cel.")
    Cp.add_data_validation(dve)
    dve.add(f"{em}2:{em}{TABLE_MAX_ROWS}")
    Cp.sheet_properties.tabColor = "2E75B6"


def build_contactmomenten(wb, cm):
    C = wb.create_sheet("Contactmomenten")
    keys = ["Datum", "Klantnummer", "Contactpersoon", "Soort", "Medewerker", "Onderwerp / samenvatting", "Vervolgactie", "Actie vóór", "Afgerond"]
    mi = build_table(C, "tblContact", MCOLS, [dict(zip(keys, x)) for x in cm], "TableStyleMedium3", maxrows=10000)
    rng = f"A2:{gcl(len(MCOLS))}10000"
    a, ad = mi["Afgerond"], mi["Actie vóór"]
    C.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(${a}2="Nee",${ad}2<>"",${ad}2<TODAY())'], fill=RED, stopIfTrue=True))
    C.conditional_formatting.add(rng, FormulaRule(formula=[f'AND(${a}2="Nee",${ad}2<>"",${ad}2<=TODAY()+7)'], fill=ORANGE, stopIfTrue=True))
    dv_list(C, "Contactsoort", f"{mi['Soort']}2:{mi['Soort']}10000")
    dv_list(C, "Intern", f"{mi['Medewerker']}2:{mi['Medewerker']}10000")
    dv_list(C, "JaNee", f"{a}2:{a}10000")
    hint(C, f"{ad}2:{ad}10000", "Actie vóór", "Datum waarop de vervolgactie klaar moet zijn. Rood = te laat, oranje = binnen 7 dagen.")
    C.sheet_properties.tabColor = "C00000"


def build_gewassen(wb, gw):
    G = wb.create_sheet("Gewassen")
    gi = build_table(G, "tblGewassen", GCOLS, [dict(zip(["Klantnummer", "Gewas", "Areaal (ha)", "Teelt", "Opmerking"], x)) for x in gw], "TableStyleMedium4", maxrows=10)
    dv_list(G, "Gewas", "C2:C10000"); dv_list(G, "Teelt", "E2:E10000")
    G.sheet_properties.tabColor = "70AD47"


def build_activiteiten_tabel(wb, acts):
    A = wb.create_sheet("Activiteiten")
    ak = ["Klantnummer", "Soort", "Activiteit", "Startdatum", "Einddatum / opgezegd per", "Rol", "Opmerking"]
    ai = build_table(A, "tblActiviteiten", ACOLS, [dict(zip(ak, x)) for x in acts], "TableStyleMedium7", maxrows=8000)
    dv_list(A, "Soort", "C2:C10000"); dv_list(A, "Rol", "G2:G10000")
    A.sheet_properties.tabColor = "548235"


def build_snel_overzicht(wb):
    Z = wb.create_sheet("Snel overzicht")
    zc = [("Bedrijfsnaam", 30), ("Plaats", 18), ("Telefoon bedrijf", 15), ("Hoofdcontact", 22), ("Mobiel", 15), ("E-mail", 26), ("Hoofdgewas", 14), ("Status", 12), ("_rij", 6), ("_zoek", 6)]
    Z.append([n for n, _ in zc])
    NROW = SNEL_OVERZICHT_ROWS
    for r in range(2, NROW + 2):
        n = r - 1
        def b(col):
            return f'IFERROR(IF(INDEX(tblBedrijven[{col}],{n})="","",INDEX(tblBedrijven[{col}],{n})),"")'
        k = f"INDEX(tblBedrijven[Klantnummer],{n})"
        rij = f'=IFERROR(IFERROR(MATCH(1,INDEX((tblContactpersonen[Klantnummer]={k})*(tblContactpersonen[Hoofdcontact]="Ja"),0),0),MATCH({k},tblContactpersonen[Klantnummer],0)),"")'
        def p(col):
            return f'IF($I{r}="","",IF(INDEX(tblContactpersonen[{col}],$I{r})="","",INDEX(tblContactpersonen[{col}],$I{r})))'
        naam = (f'=IF($I{r}="","",TRIM(INDEX(tblContactpersonen[Voornaam],$I{r})&" "&INDEX(tblContactpersonen[Tussenvoegsel],$I{r})'
                f'&" "&INDEX(tblContactpersonen[Achternaam],$I{r})))')
        Z.append(["=" + b("Bedrijfsnaam"), "=" + b("Plaats"), "=" + b("Telefoon"), naam, "=" + p("Mobiel"), "=" + p("E-mail"),
                  "=" + b("Hoofdgewas"), "=" + b("Status"), rij,
                  (f"=J{r-1}+" if r > 2 else "=") + f'IF(AND(Zoeken!$B$3<>"",A{r}<>"",ISNUMBER(SEARCH(Zoeken!$B$3,A{r}&" "&D{r}&" "&B{r}))),1,0)'])
    Z.auto_filter.ref = f"A1:H{NROW+1}"
    Z.freeze_panes = "B2"
    for cell in Z[1]:
        cell.font = B
        cell.fill = PatternFill("solid", fgColor="D9E1F2")
    for i, (_, w) in enumerate(zc, 1):
        Z.column_dimensions[gcl(i)].width = w
    Z.column_dimensions["I"].hidden = True
    Z.column_dimensions["J"].hidden = True
    Z.protection.sheet = True
    Z.protection.autoFilter = False
    Z.protection.sort = False
    Z.sheet_properties.tabColor = "7030A0"


def build_cijfers(wb):
    Q = wb.create_sheet("Cijfers")
    Q["A1"] = "Cijfers (werken zichzelf bij)"; Q["A1"].font = H
    row = 3

    def block(title, items):
        nonlocal row
        Q.cell(row, 1, title).font = B
        row += 1
        for label, f in items:
            Q.cell(row, 1, label)
            Q.cell(row, 2, "=" + f)
            row += 1
        row += 1

    block("Bedrijven per status", [(s, f'COUNTIF(tblBedrijven[Status],"{s}")') for s in LISTS["Status"]] + [("Totaal", "ROWS(tblBedrijven[Klantnummer])")])
    block("Actieve bedrijven per hoofdgewas", [(g, f'COUNTIFS(tblBedrijven[Hoofdgewas],"{g}",tblBedrijven[Status],"Actief")') for g in LISTS["Gewas"]])
    block("Acties (Contactmomenten)", [
        ("Open acties", 'COUNTIF(tblContact[Afgerond],"Nee")'),
        ("Waarvan te laat (rood)", 'COUNTIFS(tblContact[Afgerond],"Nee",tblContact[Actie vóór],"<"&TODAY())'),
        ("Waarvan binnen 7 dagen (oranje)", 'COUNTIFS(tblContact[Afgerond],"Nee",tblContact[Actie vóór],">="&TODAY(),tblContact[Actie vóór],"<="&TODAY()+7)'),
        ("Contactmomenten deze maand", 'COUNTIFS(tblContact[Datum],">="&DATE(YEAR(TODAY()),MONTH(TODAY()),1))'),
    ])
    block("Ontbrekende gegevens (voor het opschonen)", [
        ("Bedrijven zonder telefoonnummer", 'COUNTBLANK(tblBedrijven[Telefoon])'),
        ("Bedrijven zonder contactpersoon", 'COUNTIF(tblBedrijven[Aantal contactpersonen (auto)],0)'),
        ("Contactpersonen zonder mobiel én zonder e-mail", 'SUMPRODUCT((tblContactpersonen[Mobiel]="")*(tblContactpersonen[E-mail]=""))'),
        ("Contactpersonen met onbekend klantnummer", 'COUNTIF(tblContactpersonen[Bedrijfsnaam (auto)],"onbekend klantnummer")'),
        ("Dubbele klantnummers bij Bedrijven", 'SUMPRODUCT(--(COUNTIF(tblBedrijven[Klantnummer],tblBedrijven[Klantnummer])>1))'),
    ])
    Q.column_dimensions["A"].width = 46
    Q.column_dimensions["B"].width = 10
    Q.protection.sheet = True
    Q.sheet_properties.tabColor = "ED7D31"


def build_archief(wb, archief):
    R = wb.create_sheet("Archief")
    R.append(["Klantnummer", "Bedrijfsnaam", "Soort", "Activiteit", "Jaar", "Rol", "Opmerking"])
    for x in archief:
        R.append(x)
    t = Table(displayName="tblArchief", ref=f"A1:G{len(archief)+1}")
    t.tableStyleInfo = TableStyleInfo(name="TableStyleLight1", showRowStripes=True)
    R.add_table(t)
    R.freeze_panes = "A2"
    for i, w in enumerate([12, 30, 14, 24, 8, 14, 28], 1):
        R.column_dimensions[gcl(i)].width = w
    R.sheet_properties.tabColor = "A6A6A6"


def build_nakijken(wb, nakijken):
    NK = wb.create_sheet("Nakijken")
    NK.append(["Klantnummer", "Bedrijfsnaam", "Oude rij(en)", "Onderwerp", "Wat nakijken", "Gedaan"])
    for x in nakijken:
        NK.append(list(x) + [None])
    _t = Table(displayName="tblNakijken", ref=f"A1:F{max(2, len(nakijken)+1)}")
    _t.tableStyleInfo = TableStyleInfo(name="TableStyleMedium5", showRowStripes=True)
    NK.add_table(_t)
    NK.freeze_panes = "A2"
    for i, w in enumerate([12, 34, 12, 22, 90, 9], 1):
        NK.column_dimensions[gcl(i)].width = w
    _dvn = DataValidation(type="list", formula1="lijst_JaNee", allow_blank=True)
    NK.add_data_validation(_dvn); _dvn.add("F2:F2000")
    NK.sheet_properties.tabColor = "FF0000"


def main():
    parser = argparse.ArgumentParser(
        description="Zet een oud klantenbestand om naar een nieuw Excel-klantenbestand.")
    parser.add_argument("invoer", help="Pad naar het oude klantenbestand (.xlsx)")
    parser.add_argument("uitvoer", help="Pad waar het nieuwe bestand wordt opgeslagen (.xlsx)")
    args = parser.parse_args()

    try:
        data = convert(args.invoer)
    except FileNotFoundError:
        sys.exit(f"FOUT: invoerbestand niet gevonden: {args.invoer}")
    except ValueError as e:
        sys.exit(f"FOUT: {e}")

    wb = Workbook()

    uitleg.build(wb)
    build_lijsten(wb)
    build_bedrijven(wb, data["bedrijven"])
    build_contactpersonen(wb, data["personen"] or [{}])
    build_contactmomenten(wb, data["contactmomenten"])
    build_gewassen(wb, data["gewassen"] or [()])
    build_activiteiten_tabel(wb, data["activiteiten"] or [()])
    build_snel_overzicht(wb)

    zoeken.build(wb)
    klantkaart.build(wb, data["contactmomenten"], data["bedrijven"])
    activiteiten.build(wb)
    invoer.build(wb)

    build_cijfers(wb)
    build_archief(wb, data["archief"])
    build_nakijken(wb, data["nakijken"])

    order = ["Uitleg", "Zoeken", "Te doen", "Klantkaart", "Activiteitenkaart", "Invoer", "Nakijken", "Bedrijven", "Contactpersonen", "Contactmomenten", "Gewassen", "Activiteiten", "Activiteitenlijst", "Snel overzicht", "Cijfers", "Archief", "Lijsten"]
    wb._sheets = [wb[n] for n in order]
    for _n in order[7:]:
        wb[_n].sheet_state = "hidden"
    wb.active = 1
    for _ws in wb.worksheets:
        _ws.sheet_view.tabSelected = (_ws.title == "Zoeken")
    wb.save(args.uitvoer)
    print("saved", args.uitvoer)


if __name__ == "__main__":
    main()
