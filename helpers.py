"""Gedeelde constanten, styles en hulpfuncties voor het Excel-klantenbestand."""
from openpyxl.styles import Font, PatternFill
from openpyxl.worksheet.table import Table, TableStyleInfo, TableColumn, TableFormula
from openpyxl.worksheet.filters import AutoFilter
from openpyxl.worksheet.datavalidation import DataValidation
from openpyxl.utils import get_column_letter as gcl

# ---------- Teksten (NL) ----------
ZOEKVOORBEELD = "aardbei"
TITELTOEVOEGING = " (omgezet uit het oude bestand: eerst tabblad Nakijken afwerken)"

# ---------- Limieten (magische getallen op één plek) ----------
TABLE_MAX_ROWS = 3000        # max rijen met opmaak in beheertabellen
SNEL_OVERZICHT_ROWS = 3000   # rijen in Snel overzicht
MAX_ZOEK_RESULTS = 25        # getoonde zoekresultaten
MAX_TE_DOEN = 50             # getoonde open acties
MAX_GESPREKKEN = 40          # getoonde gesprekken op Klantkaart
MAX_CONTACTPERSONEN = 8      # getoonde contactpersonen op Klantkaart
MAX_GEWASSEN_KAART = 8       # getoonde gewassen op Klantkaart
MAX_ACTIVITEITEN_KAART = 15  # getoonde activiteiten op Klantkaart
MAX_DEELNEMERS = 60          # getoonde deelnemers op Activiteitenkaart
MAX_ACTIVITEITEN_LIJST = 20  # getoonde activiteiten in periodeoverzicht
ACTIVITEITENLIJST_MAXROWS = 1000  # max rijen in tabel Activiteitenlijst

# ---------- Styles ----------
H = Font(bold=True, size=14)
B = Font(bold=True)
GREY = PatternFill("solid", fgColor="EDEDED")
GREYFONT = Font(color="595959", italic=True)
RED = PatternFill("solid", fgColor="FF9999")
ORANGE = PatternFill("solid", fgColor="F4B183")

# ---------- Tabel- en formulahelpers ----------

def this(tbl, col):
    return f"{tbl}[[#This Row],[{col}]]"


def naam_lookup(tbl):
    return f'IF({this(tbl, "Klantnummer")}="","",IFERROR(INDEX(tblBedrijven[Bedrijfsnaam],MATCH({this(tbl, "Klantnummer")},tblBedrijven[Klantnummer],0)),"onbekend klantnummer"))'


def link_formula(tbl):
    return f'IFERROR(HYPERLINK("#Bedrijven!A"&(MATCH({this(tbl, "Klantnummer")},tblBedrijven[Klantnummer],0)+1),"Open bedrijf"),"")'


def index_if(tbl, col, row_ref, guard_ref=None):
    """Generieke formule: toon INDEX(tbl[col], row_ref), leeg als leeg.
    Met guard_ref: toon leeg als guard_ref leeg is."""
    inner = f'IF(INDEX({tbl}[{col}],{row_ref})="","",INDEX({tbl}[{col}],{row_ref}))'
    if guard_ref:
        return f'=IF({guard_ref}="","",{inner})'
    return f"={inner}"


def dv_list(ws, name, rng):
    d = DataValidation(type="list", formula1=f"lijst_{name}", allow_blank=True, showErrorMessage=True,
                       errorTitle="Kies uit de lijst", error="Kies een waarde uit het lijstje.")
    ws.add_data_validation(d)
    d.add(rng)


def hint(ws, rng, title, text):
    d = DataValidation(showInputMessage=True, promptTitle=title, prompt=text)
    ws.add_data_validation(d)
    d.add(rng)


def build_table(ws, name, cols, rows, style, freeze="A2", maxrows=TABLE_MAX_ROWS):
    """cols: list of (header, width, formula_or_None, numfmt_or_None). rows: list of dicts."""
    ws.append([c[0] for c in cols])
    for r, row in enumerate(rows, 2):
        for ci, (h, w, f, fmt) in enumerate(cols, 1):
            cell = ws.cell(r, ci)
            if f:
                cell.value = "=" + f
                cell.fill = GREY
                cell.font = GREYFONT
            else:
                v = row.get(h)
                cell.value = v if v not in ("", None) else None
    n = len(rows) + 1
    t = Table(displayName=name, ref=f"A1:{gcl(len(cols))}{n}")
    t.tableStyleInfo = TableStyleInfo(name=style, showRowStripes=True)
    t.tableColumns = [TableColumn(id=i, name=h, calculatedColumnFormula=TableFormula(attr_text=f) if f else None)
                      for i, (h, w, f, fmt) in enumerate(cols, 1)]
    t.autoFilter = AutoFilter(ref=t.ref)
    ws.add_table(t)
    ws.freeze_panes = freeze
    idx = {}
    for ci, (h, w, f, fmt) in enumerate(cols, 1):
        ws.column_dimensions[gcl(ci)].width = w
        idx[h] = gcl(ci)
        if fmt:
            for r in range(2, maxrows + 1):
                ws.cell(r, ci).number_format = fmt
    return idx
