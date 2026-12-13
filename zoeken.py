"""Tabbladen Zoeken en Te doen."""
from openpyxl.styles import Protection, Border, Side, Font, PatternFill
from openpyxl.worksheet.hyperlink import Hyperlink as _HL
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.formatting.rule import FormulaRule
from helpers import (H, B, RED, ORANGE, ZOEKVOORBEELD, gcl,
                     MAX_ZOEK_RESULTS, MAX_TE_DOEN, SNEL_OVERZICHT_ROWS)

KNOPFONT = Font(bold=True, color="375623", underline="single")
LINK = Font(color="0563C1", underline="single")


def build_zoeken(wb):
    S = wb.create_sheet("Zoeken")
    S["A1"] = "Zoeken"; S["A1"].font = H
    S["A3"] = "Typ een (deel van een) bedrijfsnaam, persoon of plaats:"; S["A3"].font = B
    S["B3"] = ZOEKVOORBEELD
    S["B3"].fill = PatternFill("solid", fgColor="FFF2CC"); S["B3"].font = Font(bold=True, size=12)
    S["B3"].border = Border(*(Side(style="medium", color="BF8F00"),) * 4)
    S["B3"].protection = Protection(locked=False)
    S["D3"] = f"=MAX('Snel overzicht'!$J$2:$J${SNEL_OVERZICHT_ROWS+1})&\" gevonden (max. {MAX_ZOEK_RESULTS} getoond)\""
    S["A4"] = "Klik op '+ Notitie' om een gesprek vast te leggen, op '✔ Afronden' als de actie klaar is, of op 'Klantkaart' voor de hele geschiedenis."
    S["A4"].font = Font(italic=True, color="595959")
    hdr = ["Bedrijfsnaam", "Plaats", "Telefoon bedrijf", "Hoofdcontact", "Mobiel", "E-mail", "Status",
           "Laatste contact", "Onderwerp", "Actie", "Actie vóór", "Afronden", "Notitie", "Klantkaart", "_rij", "_klantnr", "_datum", "_cmrij"]
    src = ["A", "B", "C", "D", "E", "F", "H"]
    for ci, h in enumerate(hdr, 1):
        c = S.cell(6, ci, h); c.font = B
        c.fill = PatternFill("solid", fgColor="D9E1F2" if ci <= 7 else ("E2EFDA" if ci in (12, 13, 14) else "FCE4D6"))
    for k in range(1, MAX_ZOEK_RESULTS + 1):
        r = 6 + k
        S.cell(r, 15, f"=IFERROR(MATCH({k},'Snel overzicht'!$J$2:$J${SNEL_OVERZICHT_ROWS+1},0),\"\")")
        for ci, col in enumerate(src, 1):
            S.cell(r, ci, f"=IF($O{r}=\"\",\"\",INDEX('Snel overzicht'!${col}$2:${col}${SNEL_OVERZICHT_ROWS+1},$O{r}))")
        S.cell(r, 16, f'=IF($O{r}="","",INDEX(tblBedrijven[Klantnummer],$O{r}))')
        S.cell(r, 17, f'=IF($O{r}="","",SUMPRODUCT(MAX((tblContact[Klantnummer]=$P{r})*tblContact[Datum])))')
        S.cell(r, 18, f'=IF(OR($O{r}="",$Q{r}=0),"",IFERROR(MATCH(1,INDEX((tblContact[Klantnummer]=$P{r})*(tblContact[Datum]=$Q{r})*(tblContact[Afgerond]="Nee"),0),0),MATCH(1,INDEX((tblContact[Klantnummer]=$P{r})*(tblContact[Datum]=$Q{r}),0),0)))')
        S.cell(r, 8, f'=IF($R{r}="","",INDEX(tblContact[Datum],$R{r}))').number_format = "DD-MM-YYYY"
        S.cell(r, 9, f'=IF($R{r}="","",INDEX(tblContact[Onderwerp / samenvatting],$R{r}))')
        S.cell(r, 10, f'=IF($O{r}="","",IF($R{r}="","Geen contact",IF(INDEX(tblContact[Afgerond],$R{r})="Nee","Open: "&INDEX(tblContact[Vervolgactie],$R{r}),"Afgerond")))')
        S.cell(r, 11, f'=IF($R{r}="","",IF(INDEX(tblContact[Actie vóór],$R{r})="","",INDEX(tblContact[Actie vóór],$R{r})))').number_format = "DD-MM-YYYY"
        for col, formula, font in [(12, f'=IF($R{r}="","",IF(INDEX(tblContact[Afgerond],$R{r})="Nee","✔ Afronden",""))', KNOPFONT),
                                   (13, f'=IF($O{r}="","","+ Notitie")', KNOPFONT),
                                   (14, f'=IF($O{r}="","","Klantkaart")', LINK)]:
            c = S.cell(r, col, formula)
            c.font = font
            c.hyperlink = _HL(ref=f"{gcl(col)}{r}", location=f"'Zoeken'!{gcl(col)}{r}")
    S.conditional_formatting.add(f"A7:N{6+MAX_ZOEK_RESULTS}", FormulaRule(formula=[f'AND(LEFT($J7,4)="Open",$K7<>"",$K7<TODAY())'], fill=RED, stopIfTrue=True))
    S.conditional_formatting.add(f"A7:N{6+MAX_ZOEK_RESULTS}", FormulaRule(formula=[f'AND(LEFT($J7,4)="Open",$K7<>"",$K7<=TODAY()+7)'], fill=ORANGE, stopIfTrue=True))
    for i, w in enumerate([32, 18, 15, 20, 14, 26, 12, 14, 30, 26, 12, 12, 11, 12, 6, 6, 6, 6], 1):
        S.column_dimensions[gcl(i)].width = w
    for col in "OPQR":
        S.column_dimensions[col].hidden = True
    S.freeze_panes = "B7"
    S.protection.sheet = True
    S.sheet_properties.tabColor = "FFC000"
    S.sheet_view.selection[0].activeCell = "B3"; S.sheet_view.selection[0].sqref = "B3"


def build_te_doen(wb):
    D = wb.create_sheet("Te doen")
    D["A1"] = "Te doen: acties die nog open staan"; D["A1"].font = H
    D["A3"] = "Alleen voor medewerker (leeg = iedereen):"; D["A3"].font = B
    D["B3"].fill = PatternFill("solid", fgColor="FFF2CC"); D["B3"].font = Font(bold=True, size=12)
    D["B3"].border = Border(*(Side(style="medium", color="BF8F00"),) * 4)
    D["B3"].protection = Protection(locked=False)
    _dv = DataValidation(type="list", formula1="lijst_Intern", allow_blank=True)
    D.add_data_validation(_dv); _dv.add("B3")
    AV = "tblContact[Actie vóór]"
    COND = f'(tblContact[Afgerond]="Nee")*(($B$3="")+(tblContact[Medewerker]=$B$3)>0)'
    D["D3"] = f'=SUMPRODUCT({COND})&" open, waarvan "&SUMPRODUCT({COND}*({AV}<>"")*({AV}<TODAY()))&" te laat"'
    D["D3"].font = Font(bold=True, color="C00000")
    D["A4"] = f"Rood = te laat, oranje = binnen 7 dagen. Klik op '✔ Afronden' als de actie klaar is. Er worden maximaal {MAX_TE_DOEN} acties getoond, de oudste bovenaan."
    D["A4"].font = Font(italic=True, color="595959")
    dh = ["Wanneer", "Actie vóór", "Bedrijf", "Telefoon", "Contactpersoon", "Wat moet er gebeuren", "Waar ging het over", "Medewerker", "Afronden", "Notitie", "_sleutel", "_cmrij"]
    for ci, h in enumerate(dh, 1):
        c = D.cell(6, ci, h); c.font = B
        c.fill = PatternFill("solid", fgColor="E2EFDA" if ci in (9, 10) else "D9E1F2")
    for k in range(1, MAX_TE_DOEN + 1):
        r = 6 + k
        key = f'IF({AV}="",99999,{AV})+ROW({AV})/1000000'
        D[f"K{r}"] = ArrayFormula(f"K{r}", f'=IFERROR(SMALL(IF({COND},{key}),{k}),"")')
        D[f"L{r}"] = f'=IF(K{r}="","",IF(ROUND(MOD(N(K{r}),1)*1000000,0)<2,"",ROUND(MOD(K{r},1)*1000000,0)-1))'
        D[f"B{r}"] = f'=IF(L{r}="","",IF(INDEX({AV},L{r})="","",INDEX({AV},L{r})))'
        D[f"B{r}"].number_format = "DD-MM-YYYY"
        D[f"A{r}"] = f'=IF(L{r}="","",IF(B{r}="","Geen datum",IF(B{r}<TODAY(),"Te laat",IF(B{r}<=TODAY()+7,"Deze week","Later"))))'
        D[f"C{r}"] = f'=IF(L{r}="","",INDEX(tblContact[Bedrijfsnaam (auto)],L{r}))'
        D[f"D{r}"] = f'=IF(L{r}="","",IFERROR(INDEX(tblBedrijven[Telefoon],MATCH(INDEX(tblContact[Klantnummer],L{r}),tblBedrijven[Klantnummer],0))&"",""))'
        D[f"E{r}"] = f'=IF(L{r}="","",INDEX(tblContact[Contactpersoon],L{r})&"")'
        D[f"F{r}"] = f'=IF(L{r}="","",INDEX(tblContact[Vervolgactie],L{r})&"")'
        D[f"G{r}"] = f'=IF(L{r}="","",INDEX(tblContact[Onderwerp / samenvatting],L{r})&"")'
        D[f"H{r}"] = f'=IF(L{r}="","",INDEX(tblContact[Medewerker],L{r})&"")'
        for col, txt in [("I", "✔ Afronden"), ("J", "+ Notitie")]:
            c = D[f"{col}{r}"]
            c.value = f'=IF(L{r}="","","{txt}")'
            c.font = KNOPFONT
            c.hyperlink = _HL(ref=f"{col}{r}", location=f"'Te doen'!{col}{r}")
    D.conditional_formatting.add(f"A7:J{6+MAX_TE_DOEN}", FormulaRule(formula=['$A7="Te laat"'], fill=RED, stopIfTrue=True))
    D.conditional_formatting.add(f"A7:J{6+MAX_TE_DOEN}", FormulaRule(formula=['$A7="Deze week"'], fill=ORANGE, stopIfTrue=True))
    for i, w in enumerate([12, 12, 32, 15, 20, 30, 32, 12, 12, 11, 8, 8], 1):
        D.column_dimensions[gcl(i)].width = w
    for col in "KL":
        D.column_dimensions[col].hidden = True
    D.freeze_panes = "A7"
    D.protection.sheet = True
    D.sheet_properties.tabColor = "C00000"


def build(wb):
    build_zoeken(wb)
    build_te_doen(wb)
