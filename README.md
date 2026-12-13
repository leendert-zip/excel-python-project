# Excel-Python-Project

Genereert een Excel-klantenbestand (.xlsx) uit een oud klantenbestand.
Werkt op Windows en macOS (Python 3 + openpyxl).

## Installatie

```bash
pip install -r requirements.txt        # Windows
pip3 install -r requirements.txt       # macOS
```

Zorg dat `python` (Windows) of `python3` (macOS) in je PATH staat.

## Gebruik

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
uit `installatie-invoerknoppen.md` eenmalig in `ThisWorkbook` is geplakt.
Sla het bestand daarna op als `.xlsm` (Excel desktop, Windows én macOS).
Let op: bij opnieuw genereren via `main.py` moet de VBA opnieuw worden
geplakt, omdat elke run een nieuwe werkmap maakt.

## Cross-platform notities

- Geen hardcoded paden: alle paden komen uit de commandoregel.
- Modules importeren elkaar relatief binnen dezelfde map; start het
  script altijd vanuit de projectmap.
- openpyxl slaat formules in het Engels op; Excel vertaalt ze automatisch
  naar de taal van de installatie (dus ook Nederlandse Excel werkt).
