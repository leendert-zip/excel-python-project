"""Tabbladen Activiteitenlijst (verborgen) en Activiteitenkaart."""
from openpyxl.styles import Protection, Border, Side, Alignment, Font, PatternFill
from openpyxl.worksheet.hyperlink import Hyperlink as _HL
from openpyxl.worksheet.formula import ArrayFormula
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.workbook.defined_name import DefinedName
from helpers import (H, B, gcl, build_table, dv_list, hint, index_if,
                     MAX_ACTIVITEITEN_LIJST, MAX_DEELNEMERS, ACTIVITEITENLIJST_MAXROWS)

AL = "tblActiviteitenlijst"
TA = "tblActiviteiten"


def build(wb, events=None, kaartvoorbeeld=None):
    _ev = events or [{}]

    # ---------- Activiteitenlijst (verborgen) ----------
    ALs = wb.create_sheet("Activiteitenlijst")
    alcols = [("Naam", 34, None, None), ("Soort", 18, None, None), ("Begindatum", 12, None, "DD-MM-YYYY"),
              ("Einddatum", 12, None, "DD-MM-YYYY"), ("Begintijd", 10, None, "hh:mm"), ("Eindtijd", 10, None, "hh:mm"),
              ("Locatie", 34, None, None), ("Opmerking", 30, None, None),
              ("Aantal deelnemers (auto)", 14, f'IF({AL}[[#This Row],[Naam]]="","",COUNTIF({TA}[Activiteit],{AL}[[#This Row],[Naam]]))', "0")]
    build_table(ALs, AL, alcols, _ev, "TableStyleMedium6", maxrows=ACTIVITEITENLIJST_MAXROWS)
    dv_list(ALs, "Soort", "B2:B1000")
    hint(ALs, "A2:A1000", "Naam", "Unieke naam, bijv. met jaartal: Peendag 2027. Deze naam koppelt de deelnemers aan de activiteit.")
    hint(ALs, "D2:D1000", "Einddatum", "Alleen invullen als de activiteit meer dan één dag duurt.")
    hint(ALs, "E2:F1000", "Tijd", "Schrijf als 09:30.")
    ALs.sheet_properties.tabColor = "548235"
    wb.defined_names["lst_activiteiten"] = DefinedName("lst_activiteiten", attr_text=f"{AL}[Naam]")

    # ---------- Activiteitenkaart ----------
    AK = wb.create_sheet("Activiteitenkaart")
    GEEL = PatternFill("solid", fgColor="FFF2CC")
    _rand = Border(*(Side(style="medium", color="BF8F00"),) * 4)

    def _invoer(ref, fmt=None):
        c = AK[ref]
        c.fill = GEEL
        c.protection = Protection(locked=False)
        c.border = _rand
        c.font = Font(bold=True, size=12)
        if fmt:
            c.number_format = fmt
            c.alignment = Alignment(horizontal="left")

    AK["A1"] = "Activiteiten: zoeken op periode, en per activiteit de tijd, locatie en deelnemers"; AK["A1"].font = H
    AK["A3"] = "Van:"; AK["C3"] = "t/m:"; AK["E3"] = "Zoekwoord (naam, plaats of soort):"
    for _c in ("A3", "C3", "E3"):
        AK[_c].font = B
        AK[_c].alignment = Alignment(horizontal="right")
    _invoer("B3", "DD-MM-YYYY"); _invoer("D3", "DD-MM-YYYY"); _invoer("F3")
    _dvd = DataValidation(type="date", operator="greaterThan", formula1="1", allow_blank=True, showErrorMessage=True,
                          errorTitle="Datum", error="Typ een datum, bijvoorbeeld 01-12-2026.")
    AK.add_data_validation(_dvd); _dvd.add("B3"); _dvd.add("D3")
    AK["A4"] = "Tip: 'Van' leeg = vanaf vandaag. 't/m' leeg = alles daarna. Klik op 'Bekijk' voor tijd, locatie en deelnemers."
    AK["A4"].font = Font(italic=True, color="595959")

    # verborgen hulpcellen
    AK["L3"] = '=IF(ISNUMBER($B$3),$B$3,TODAY())'
    AK["L4"] = '=IF(ISNUMBER($D$3),$D$3,2958465)'
    COND = (f'({AL}[Naam]<>"")*ISNUMBER({AL}[Begindatum])*({AL}[Begindatum]<=$L$4)'
            f'*(IF(ISNUMBER({AL}[Einddatum]),{AL}[Einddatum],{AL}[Begindatum])>=$L$3)'
            f'*IF($F$3="",1,ISNUMBER(SEARCH($F$3,{AL}[Naam]&" "&{AL}[Locatie]&" "&{AL}[Soort])))')
    AK["L6"] = ArrayFormula("L6", f"=SUM(IF({COND},1,0))")

    BLAUW = PatternFill("solid", fgColor="1F4E78")
    KOP = PatternFill("solid", fgColor="D9E1F2")

    def _kop(row, formula):
        for col in range(1, 10):
            AK.cell(row, col).fill = BLAUW
        AK.cell(row, 1, formula).font = Font(bold=True, color="FFFFFF", size=12)

    def _kolomkoppen(row, namen):
        for ci, n in enumerate(namen, 1):
            c = AK.cell(row, ci, n); c.font = B; c.fill = KOP

    def _knopcel(ref, formula):
        c = AK[ref]
        c.value = formula
        c.font = Font(bold=True, color="375623", underline="single")
        c.hyperlink = _HL(ref=ref, location=f"'Activiteitenkaart'!{ref}")

    # Lijst met activiteiten in de gekozen periode
    LS, LN = 8, MAX_ACTIVITEITEN_LIJST
    _kop(6, '="Activiteiten in deze periode ("&$L$6&"), op datum"')
    _kolomkoppen(7, ["Datum", "t/m", "Begintijd", "Eindtijd", "Naam", "Locatie", "Soort", "Deelnemers", ""])

    def _al(r, col):
        return index_if(AL, col, f"$K{r}", f"$K{r}")

    for k in range(1, LN + 1):
        r = LS + k - 1
        AK[f"J{r}"] = ArrayFormula(f"J{r}", f'=IFERROR(SMALL(IF({COND},{AL}[Begindatum]+ROW({AL}[Naam])/1000000),{k}),"")')
        AK[f"K{r}"] = f'=IF(J{r}="","",IF(ROUND(MOD(N(J{r}),1)*1000000,0)<2,"",ROUND(MOD(J{r},1)*1000000,0)-1))'
        AK[f"A{r}"] = _al(r, "Begindatum"); AK[f"A{r}"].number_format = "DD-MM-YYYY"
        AK[f"B{r}"] = (f'=IF($K{r}="","",IF(OR(INDEX({AL}[Einddatum],$K{r})="",INDEX({AL}[Einddatum],$K{r})=INDEX({AL}[Begindatum],$K{r})),"",'
                       f'INDEX({AL}[Einddatum],$K{r})))')
        AK[f"B{r}"].number_format = "DD-MM-YYYY"
        AK[f"C{r}"] = _al(r, "Begintijd"); AK[f"C{r}"].number_format = "hh:mm"
        AK[f"D{r}"] = _al(r, "Eindtijd"); AK[f"D{r}"].number_format = "hh:mm"
        AK[f"E{r}"] = _al(r, "Naam")
        AK[f"F{r}"] = _al(r, "Locatie")
        AK[f"G{r}"] = _al(r, "Soort")
        AK[f"H{r}"] = f'=IF($K{r}="","",INDEX({AL}[Aantal deelnemers (auto)],$K{r}))'
        AK[f"H{r}"].alignment = Alignment(horizontal="center")
        _knopcel(f"I{r}", f'=IF($K{r}="","","Bekijk")')
        for col in "ACD":
            AK[f"{col}{r}"].alignment = Alignment(horizontal="left")
    AK[f"A{LS+LN}"] = f'=IF($L$6>{LN},"Er zijn meer dan {LN} activiteiten gevonden: kies een kortere periode of typ een zoekwoord.",IF($L$6=0,"Geen activiteiten gevonden in deze periode.",""))'
    AK[f"A{LS+LN}"].font = Font(italic=True, color="C00000")

    # Activiteitenkaart
    KR = 31
    _kop(KR - 1, "Activiteitenkaart")
    AK[f"A{KR}"] = "Activiteit:"; AK[f"A{KR}"].font = B
    AK.merge_cells(f"B{KR}:D{KR}")
    for _c in ("B", "C", "D"):
        _invoer(f"{_c}{KR}")
    _dva = DataValidation(type="list", formula1="lst_activiteiten", allow_blank=True, showErrorMessage=False)
    AK.add_data_validation(_dva); _dva.add(f"B{KR}")
    AK[f"L{KR}"] = (f'=IF($B${KR}="","",IFERROR(MATCH($B${KR},{AL}[Naam],0),'
                    f'IF(COUNTIF({AL}[Naam],"*"&$B${KR}&"*")=1,MATCH("*"&$B${KR}&"*",{AL}[Naam],0),"")))')
    AK[f"L{KR+1}"] = f'=IF($L${KR}="","",INDEX({AL}[Naam],$L${KR}))'
    AK[f"E{KR}"] = (f'=IF($B${KR}="","Kies een activiteit uit het lijstje of klik hierboven op Bekijk",IF($L${KR}<>"","Gevonden: "&$L${KR+1},'
                    f'COUNTIF({AL}[Naam],"*"&$B${KR}&"*")&" activiteiten gevonden: typ meer letters of kies uit het lijstje"))')
    AK[f"E{KR}"].font = Font(bold=True, color="375623")
    _knopcel(f"G{KR}", f'=IF($L${KR}="","","+ Deelnemer")')

    def _av(col):
        return index_if(AL, col, f"$L${KR}", f"$L${KR}")

    for row, l1, f1, fmt1, l2, f2, fmt2 in [
            (KR + 2, "Datum", _av("Begindatum"), "DD-MM-YYYY", "t/m", _av("Einddatum"), "DD-MM-YYYY"),
            (KR + 3, "Begintijd", _av("Begintijd"), "hh:mm", "Eindtijd", _av("Eindtijd"), "hh:mm"),
            (KR + 4, "Soort", _av("Soort"), None, "Locatie", _av("Locatie"), None),
            (KR + 5, "Deelnemers", f'=IF($L${KR}="","",INDEX({AL}[Aantal deelnemers (auto)],$L${KR}))', "0", "Opmerking", _av("Opmerking"), None)]:
        AK.cell(row, 1, l1).font = B
        c = AK.cell(row, 2, f1); c.alignment = Alignment(horizontal="left")
        if fmt1:
            c.number_format = fmt1
        AK.cell(row, 4, l2).font = B
        c = AK.cell(row, 5, f2); c.alignment = Alignment(horizontal="left")
        if fmt2:
            c.number_format = fmt2

    # Deelnemers
    DK = KR + 7
    DS, DN = DK + 2, MAX_DEELNEMERS
    _kop(DK, f'="Deelnemers ("&IF($L${KR+1}="",0,COUNTIF({TA}[Activiteit],$L${KR+1}))&")"')
    _kolomkoppen(DK + 1, ["Rol", "Contactpersoon", "", "", "Bedrijf", "Plaats", "Telefoon", "Opmerking", ""])
    for k in range(1, DN + 1):
        r = DS + k - 1
        AK[f"J{r}"] = ArrayFormula(f"J{r}", f'=IF($L${KR+1}="","",IFERROR(SMALL(IF({TA}[Activiteit]=$L${KR+1},ROW({TA}[Activiteit])/1000000),{k}),""))')
        AK[f"K{r}"] = f'=IF(J{r}="","",IF(ROUND(MOD(N(J{r}),1)*1000000,0)<2,"",ROUND(MOD(J{r},1)*1000000,0)-1))'
        AK[f"L{r}"] = f'=IF(K{r}="","",IFERROR(MATCH(INDEX({TA}[Klantnummer],K{r}),tblBedrijven[Klantnummer],0),""))'
        AK[f"A{r}"] = f'=IF($K{r}="","",IF(INDEX({TA}[Rol],$K{r})="","",INDEX({TA}[Rol],$K{r})))'
        AK[f"B{r}"] = f"=IF($L{r}=\"\",\"\",IF(INDEX('Snel overzicht'!$D:$D,$L{r}+1)=\"\",\"\",INDEX('Snel overzicht'!$D:$D,$L{r}+1)))"
        AK[f"E{r}"] = f'=IF($L{r}="",IF($K{r}="","","onbekend klantnummer"),INDEX(tblBedrijven[Bedrijfsnaam],$L{r}))'
        AK[f"F{r}"] = f'=IF($L{r}="","",IF(INDEX(tblBedrijven[Plaats],$L{r})="","",INDEX(tblBedrijven[Plaats],$L{r})))'
        AK[f"G{r}"] = (f"=IF($L{r}=\"\",\"\",IF(INDEX('Snel overzicht'!$E:$E,$L{r}+1)<>\"\",INDEX('Snel overzicht'!$E:$E,$L{r}+1),"
                       f"IF(INDEX(tblBedrijven[Telefoon],$L{r})=\"\",\"\",INDEX(tblBedrijven[Telefoon],$L{r}))))")
        AK[f"H{r}"] = f'=IF($K{r}="","",IF(INDEX({TA}[Opmerking],$K{r})="","",INDEX({TA}[Opmerking],$K{r})))'
        _knopcel(f"I{r}", f'=IF($L{r}="","","Klantkaart")')
    AK.cell(DS + DN, 1, f"Er worden maximaal {DN} deelnemers getoond. Alle deelnemers staan in de tabel Activiteiten (via beheer).").font = Font(italic=True, color="595959")

    for i, w in enumerate([12, 13, 10, 10, 34, 26, 16, 22, 11, 8, 6, 6], 1):
        AK.column_dimensions[gcl(i)].width = w
    for col in "JKL":
        AK.column_dimensions[col].hidden = True
    AK.freeze_panes = "A5"
    AK.protection.sheet = True
    AK.sheet_properties.tabColor = "548235"
    AK.sheet_view.selection[0].activeCell = "B3"; AK.sheet_view.selection[0].sqref = "B3"
    if kaartvoorbeeld:
        AK[f"B{KR}"] = kaartvoorbeeld
