# Installatie van de invoerknoppen (VBA)

Het gegenereerde Excel-bestand bevat geen macro's. De knoppen werken pas
nadat onderstaande VBA eenmalig is geïmporteerd. Dit werkt op
**Excel desktop voor Windows én macOS**.

## Stappen

1. Open het gegenereerde `.xlsx`-bestand in Excel.
2. Open de VBA-editor: **Alt+F11** (Windows) of **Option+F11** (macOS).
3. Dubbelklik in de projectverkenner op **ThisWorkbook**
   (in Nederlandse Excel: **DezeWerkmap**) — dus NIET op een tabblad.
4. Plak de inhoud van `invoerknoppen.bas` in het codevenster.
   - Stond er eerder code in een tabblad (bijv. "Blad3 (Invoer)")? Haal die daar weg.
5. Sluit de VBA-editor (**Ctrl+Q** / **Cmd+Q**).
6. Sla het bestand op als **Excel-werkmap met macro's (*.xlsm)**:
   Bestand > Opslaan als > bestandstype .xlsm.
7. Heropen het `.xlsm`-bestand en klik bij de beveiligingswaarschuwing op
   **Macro's inschakelen**.

## Opgelet

- Verander de kolomnamen in de tabellen niet en verwijder geen tabbladen:
  de VBA zoekt tabellen en kolommen op naam.
- Bij opnieuw genereren van het bestand via `start.bat` / `start.command`
  moet je de VBA opnieuw importeren, omdat elke run een nieuwe werkmap maakt.
