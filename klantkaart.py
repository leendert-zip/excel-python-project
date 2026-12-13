"""Tabblad Klantkaart: alle gegevens en de hele geschiedenis van één klant."""
from openpyxl.styles import Protection, Border, Side, Alignment, Font, PatternFill
from openpyxl.worksheet.hyperlink import Hyperlink as _HL
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from helpers import (H, B, RED, ORANGE, gcl, index_if,
                     MAX_GESPREKKEN, MAX_CONTACTPERSONEN, MAX_GEWASSEN_KAART, MAX_ACTIVITEITEN_KAART)


def build(wb, contactmomenten, bedrijven):
    K = wb.create_sheet("Klantkaart")
    K["A1"] = "Klantkaart: alle gegevens en de hele geschiedenis van één klant"; K["A1"].font = H
    K["A3"] = "Klant:"; K["A3"].font = B
    K.merge_cells("B3:D3")
    for _c in ("B3", "C3", "D3"):
        K[_c].fill = PatternFill("solid", fgColor="FFF2CC")
        K[_c].protection = Protection(locked=False)
        K[_c].border = Border(*(Side(style="medium", color="BF8F00"),) * 4)
    K["B3"].font = Font(bold=True, size=12)
    # voorbeeld: het bedrijf met de meeste gesprekken
    try:
        from collections import Counter as _C
        _top = _C(x[1] for x in contactmomenten if len(x) > 1).most_common(1)
        _nr = _top[0][0] if _top else bedrijven[0]["Klantnummer"]
        K["B3"] = next(b_["Bedrijfsnaam"] for b_ in bedrijven if b_["Klantnummer"] == _nr)
    except Exception:
        pass
    _dvk = DataValidation(type="list", formula1="lst_bedrijven", allow_blank=True, showErrorMessage=False)
    K.add_data_validation(_dvk); _dvk.add("B3")
    # J3 = klantnummer, K3 = rij in tblBedrijven, K4 = volledige naam
    K["J3"] = ('=IF($B$3="","",IFERROR(INDEX(tblBedrijven[Klantnummer],MATCH($B$3,tblBedrijven[Bedrijfsnaam],0)),'
               'IF(COUNTIF(tblBedrijven[Bedrijfsnaam],"*"&$B$3&"*")=1,INDEX(tblBedrijven[Klantnummer],MATCH("*"&$B$3&"*",tblBedrijven[Bedrijfsnaam],0)),"")))')
    K["K3"] = '=IF($J$3="","",MATCH($J$3,tblBedrijven[Klantnummer],0))'
    K["K4"] = '=IF($K$3="","",INDEX(tblBedrijven[Bedrijfsnaam],$K$3))'
    K["E3"] = ('=IF($B$3="","Typ een deel van de bedrijfsnaam of kies uit het lijstje",IF($J$3<>"","Gevonden: "&$K$4,'
               'COUNTIF(tblBedrijven[Bedrijfsnaam],"*"&$B$3&"*")&" bedrijven gevonden: typ meer letters of kies uit het lijstje"))')
    K["E3"].font = Font(bold=True, color="375623")
    K["G3"] = '=IF($J$3="","","+ Notitie")'
    K["G3"].font = Font(bold=True, color="375623", underline="single")
    K["G3"].hyperlink = _HL(ref="G3", location="'Klantkaart'!G3")
    K["A4"] = "Tip: in Zoeken kom je hier met de knop 'Klantkaart'. Met '+ Notitie' leg je meteen een nieuw gesprek vast."
    K["A4"].font = Font(italic=True, color="595959")

    BLAUW = PatternFill("solid", fgColor="1F4E78")
    KOP = PatternFill("solid", fgColor="D9E1F2")

    def kop(row, formula):
        for col in range(1, 9):
            K.cell(row, col).fill = BLAUW
        K.cell(row, 1, formula).font = Font(bold=True, color="FFFFFF", size=12)

    def kolomkoppen(row, namen):
        for ci, n in enumerate(namen, 1):
            c = K.cell(row, ci, n); c.font = B; c.fill = KOP

    def bv(col):
        return index_if("tblBedrijven", col, "$K$3", "$K$3")

    # Bedrijfsgegevens
    kop(6, "Bedrijfsgegevens")
    paren = [(7, "Adres", '=IF($K$3="","",TRIM(INDEX(tblBedrijven[Adres],$K$3)&", "&INDEX(tblBedrijven[Postcode],$K$3)&" "&INDEX(tblBedrijven[Plaats],$K$3)))', "Telefoon", bv("Telefoon")),
             (8, "Status", bv("Status"), "E-mail", bv("E-mail algemeen")),
             (9, "Type", bv("Type"), "Hoofdgewas", bv("Hoofdgewas")),
             (10, "Klantnummer", '=IF($J$3="","",$J$3)', "Laatst gewijzigd", bv("Laatst gewijzigd")),
             (11, "Opmerkingen", bv("Opmerkingen"), None, None)]
    for row, l1, f1, l2, f2 in paren:
        K.cell(row, 1, l1).font = B
        K.cell(row, 2, f1)
        if l2:
            K.cell(row, 4, l2).font = B
            K.cell(row, 5, f2)
    K["E10"].number_format = "DD-MM-YYYY"; K["E10"].alignment = Alignment(horizontal="left")
    K["B10"].alignment = Alignment(horizontal="left")

    def lijst(start, n, cond, key, agg, tabel, kolommen, fmt=None):
        """n rijen; J = sorteersleutel (matrixformule), K = rijnummer in de tabel; kolommen = [(kolomletter, formule-op-rij)]"""
        for k in range(1, n + 1):
            r = start + k - 1
            K[f"J{r}"] = ArrayFormula(f"J{r}", f'=IF($J$3="","",IFERROR({agg}(IF({cond},{key}),{k}),""))')
            K[f"K{r}"] = f'=IF(J{r}="","",IF(ROUND(MOD(N(J{r}),1)*1000000,0)<2,"",ROUND(MOD(J{r},1)*1000000,0)-1))'
            for col, f in kolommen:
                K[f"{col}{r}"] = "=" + f.replace("#", f"$K{r}").replace("@", f"K{r}")
                if fmt and col in fmt:
                    K[f"{col}{r}"].number_format = fmt[col]

    def tv(tbl, col):
        return f'IF(@="","",IF(INDEX({tbl}[{col}],#)="","",INDEX({tbl}[{col}],#)))'

    # Contactpersonen (hoofdcontact eerst, vertrokken onderaan)
    CP = "tblContactpersonen"
    kop(13, f'="Contactpersonen ("&IF($J$3="",0,COUNTIF({CP}[Klantnummer],$J$3))&")"')
    kolomkoppen(14, ["Hoofdcontact", "Naam", "Functie", "Mobiel", "E-mail", "Telefoon direct", "Status"])
    naam = f'IF(@="","",TRIM(INDEX({CP}[Aanhef],#)&" "&INDEX({CP}[Voornaam],#)&" "&INDEX({CP}[Tussenvoegsel],#)&" "&INDEX({CP}[Achternaam],#)))'
    lijst(15, MAX_CONTACTPERSONEN, f"{CP}[Klantnummer]=$J$3",
          f'({CP}[Hoofdcontact]<>"Ja")+({CP}[Status]="Vertrokken")*2+ROW({CP}[Klantnummer])/1000000', "SMALL", CP,
          [("A", tv(CP, "Hoofdcontact")), ("B", naam), ("C", tv(CP, "Functie")), ("D", tv(CP, "Mobiel")),
           ("E", tv(CP, "E-mail")), ("F", tv(CP, "Telefoon direct")), ("G", tv(CP, "Status"))])

    # Gesprekken: nieuwste bovenaan
    CM = "tblContact"
    GS, GN = 26, MAX_GESPREKKEN
    kop(24, f'="Gesprekken en notities ("&IF($J$3="",0,COUNTIF({CM}[Klantnummer],$J$3))&"), nieuwste bovenaan"')
    kolomkoppen(25, ["Datum", "Soort", "Medewerker", "Contactpersoon", "Onderwerp / samenvatting", "Vervolgactie", "Actie vóór", "Afgerond"])
    lijst(GS, GN, f"{CM}[Klantnummer]=$J$3", f"IF(ISNUMBER({CM}[Datum]),{CM}[Datum],0)+ROW({CM}[Datum])/1000000", "LARGE", CM,
          [("A", tv(CM, "Datum")), ("B", tv(CM, "Soort")), ("C", tv(CM, "Medewerker")), ("D", tv(CM, "Contactpersoon")),
           ("E", tv(CM, "Onderwerp / samenvatting")), ("F", tv(CM, "Vervolgactie")), ("G", tv(CM, "Actie vóór")), ("H", tv(CM, "Afgerond"))],
          fmt={"A": "DD-MM-YYYY", "G": "DD-MM-YYYY"})
    for r in range(GS, GS + GN):
        K[f"E{r}"].alignment = Alignment(wrap_text=True, vertical="top")
        K[f"F{r}"].alignment = Alignment(wrap_text=True, vertical="top")
    K.conditional_formatting.add(f"A{GS}:H{GS+GN-1}", FormulaRule(formula=[f'AND($H{GS}="Nee",$G{GS}<>"",$G{GS}<TODAY())'], fill=RED, stopIfTrue=True))
    K.conditional_formatting.add(f"A{GS}:H{GS+GN-1}", FormulaRule(formula=[f'AND($H{GS}="Nee",$G{GS}<>"",$G{GS}<=TODAY()+7)'], fill=ORANGE, stopIfTrue=True))
    K.cell(GS + GN, 1, f"Er worden maximaal {MAX_GESPREKKEN} gesprekken getoond. Oudere gesprekken staan in de tabel Contactmomenten (via beheer).").font = Font(italic=True, color="595959")

    # Gewassen
    GW = "tblGewassen"
    g0 = GS + GN + 2
    kop(g0, f'="Gewassen ("&IF($J$3="",0,COUNTIF({GW}[Klantnummer],$J$3))&")"')
    kolomkoppen(g0 + 1, ["Gewas", "Areaal (ha)", "Teelt", "Opmerking"])
    lijst(g0 + 2, MAX_GEWASSEN_KAART, f"{GW}[Klantnummer]=$J$3", f"ROW({GW}[Klantnummer])/1000000", "SMALL", GW,
          [("A", tv(GW, "Gewas")), ("B", tv(GW, "Areaal (ha)")), ("C", tv(GW, "Teelt")), ("D", tv(GW, "Opmerking"))])

    # Activiteiten: nieuwste bovenaan
    AC = "tblActiviteiten"
    a0 = g0 + 11
    kop(a0, f'="Activiteiten en abonnementen ("&IF($J$3="",0,COUNTIF({AC}[Klantnummer],$J$3))&")"')
    kolomkoppen(a0 + 1, ["Startdatum", "Soort", "Rol", "Activiteit", "Opmerking", "Einddatum"])
    lijst(a0 + 2, MAX_ACTIVITEITEN_KAART, f"{AC}[Klantnummer]=$J$3", f"IF(ISNUMBER({AC}[Startdatum]),{AC}[Startdatum],0)+ROW({AC}[Startdatum])/1000000", "LARGE", AC,
          [("A", tv(AC, "Startdatum")), ("B", tv(AC, "Soort")), ("C", tv(AC, "Rol")), ("D", tv(AC, "Activiteit")),
           ("E", tv(AC, "Opmerking")), ("F", tv(AC, "Einddatum / opgezegd per"))],
          fmt={"A": "DD-MM-YYYY", "F": "DD-MM-YYYY"})

    for i, w in enumerate([13, 26, 16, 22, 42, 30, 12, 10, 4, 8, 8], 1):
        K.column_dimensions[gcl(i)].width = w
    for col in "IJK":
        K.column_dimensions[col].hidden = True
    K.freeze_panes = "A5"
    K.protection.sheet = True
    K.sheet_properties.tabColor = "2E75B6"
    K.sheet_view.selection[0].activeCell = "B3"; K.sheet_view.selection[0].sqref = "B3"
