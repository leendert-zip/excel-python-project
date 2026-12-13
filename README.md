# Excel-Python-Project

Genereert een Excel-klantenbestand (.xlsx) uit een oud klantenbestand.
Werkt op Windows en macOS (Python 3 + openpyxl).

## One-click (aanbevolen)

Geen zin om commando's te typen? Gebruik de launcher:

- **Windows:** dubbelklik `start.bat`
- **macOS:** dubbelklik `start.command` (bij de eerste keer: rechtsklik → Open,
  daarna mag het dubbelklikken via Gatekeeper).

De launcher regelt automatisch:

1. zoekt Python (`py -3` / `python` / `python3`) en controleert of het pad klopt;
2. installeert `openpyxl` via pip als dat nog niet is gebeurd;
3. pakt het invoerbestand: sleep een `.xlsx` op het launcher-venster, of zet
   het bestand in de projectmap met de naam `oud-bestand.xlsx`;
4. genereert `<naam>-nieuw.xlsx` naast het invoerbestand en opent het bestand.

Daarna in Excel: importeer `invoerknoppen.bas` in `ThisWorkbook` en sla op als
`.xlsm` — zie `installatie-invoerknoppen.md`.

## Handmatig ( vanaf de commandoregel )

```bash
pip install -r requirements.txt        # Windows
pip3 install -r requirements.txt       # macOS
```

Zorg dat `python` (Windows) of `python3` (macOS) in je PATH staat.

```bash
python main.py <oud-bestand.xlsx> <nieuw-bestand.xlsx>     # Windows
python3 main.py <oud-bestand.xlsx> <nieuw-bestand.xlsx>    # macOS
```

Voorbeeld:

```bash
python3 main.py "oud klantenbestand.xlsx" "klantenbestand-nieuw.xlsx"
```

Paden met spaties zet je tussen aanhalingstekens. Relatieve en absolute
paden werken beide, op elk besturingssysteem.

## Bestandsstructuur

| Bestand | Rol |
|---|---|
| `main.py` | Entrypoint: argparse + orchestratie |
| `helpers.py` | Gedeelde constanten, styles en hulpfuncties |
| `omzetten.py` | `convert()`: oud bestand → data |
| `uitleg.py` / `zoeken.py` / `klantkaart.py` / `activiteiten.py` / `invoer.py` | Tabblad-builders (`build(wb, ...)`) |

## Macro's (knoppen)

Het gegenereerde bestand is macro-vrij. De knoppen werken pas nadat de VBA
uit `invoerknoppen.bas` eenmalig in `ThisWorkbook` is geïmporteerd —
zie `installatie-invoerknoppen.md` voor de stappen. Sla het bestand daarna
op als `.xlsm` (Excel desktop, Windows én macOS).
Let op: bij opnieuw genereren via de launcher moet de VBA opnieuw worden
geïmporteerd, omdat elke run een nieuwe werkmap maakt.

## Cross-platform notities

- Geen hardcoded paden: alle paden komen uit de commandoregel.
- Modules importeren elkaar relatief binnen dezelfde map; start het
  script altijd vanuit de projectmap.
- openpyxl slaat formules in het Engels op; Excel vertaalt ze automatisch
  naar de taal van de installatie (dus ook Nederlandse Excel werkt).
