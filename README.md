# Word-Makros für den juristischen Schriftsatz

Eine Sammlung von VBA-Makros für Microsoft Word, die das Arbeiten an juristischen Schriftsätzen erleichtern: Platzhalter setzen, zwischen Platzhaltern navigieren und typografisch korrekte geschützte Leerzeichen einfügen.

---

## Installation

1. **VBA-Editor öffnen** mit `Alt + F11`
2. **Makros importieren** (empfohlen):
   - Im VBA-Editor: *Datei → Datei importieren*
   - Datei `SchriftsatzTools.bas` auswählen – sie enthält alle drei Makros in einer einzigen Datei
   - Alternativ können die einzelnen `.bas`-Dateien aus dem Ordner `makros/` importiert werden
3. **In `Normal.dotm` speichern**, damit die Makros in allen Word-Dokumenten verfügbar sind:
   - Im VBA-Editor sicherstellen, dass das Modul unter `Normal` (nicht unter dem aktuellen Dokument) gespeichert ist
   - `Strg + S` zum Speichern

---

## Makros

| Makro | Datei | Funktion | Empfohlener Shortcut |
|---|---|---|---|
| `PlatzhalterEinfuegen` | `01_PlatzhalterEinfuegen.bas` | Ersetzt die aktuelle Auswahl (oder Cursorposition) durch den Platzhalter `[*]`, der gelb hinterlegt wird. | `Alt + P` |
| `NaechstenPlatzhalterAnspringen` | `02_NaechstenPlatzhalterAnspringen.bas` | Springt zum nächsten `[*]`-Platzhalter im Dokument und markiert ihn. Suche läuft am Dokumentende automatisch vom Anfang weiter. | `Alt + N` |
| `GeschuetzteLeerzeichenEinfuegen` | `03_GeschuetzteLeerzeichenEinfuegen.bas` | Ersetzt im gesamten Dokument normale Leerzeichen nach juristischen Kürzeln (§, Abs., Nr., Art., Rn., S., Hs., lit., Alt., Var., Bl., Ziff., Kap.) durch geschützte Leerzeichen (`Chr(160)`). | `Alt + G` |

---

## Tastaturkürzel einrichten

1. *Datei → Optionen → Menüband anpassen*
2. Unten links auf **Tastenkombinationen: Anpassen** klicken
3. Kategorie **Makros** wählen
4. Das gewünschte Makro auswählen und den Shortcut (z. B. `Alt + P`) in das Feld *Neue Tastenkombination* eingeben
5. **Zuweisen** klicken und mit **Schließen** bestätigen

---

## Hinweise

- **Idempotenz:** `GeschuetzteLeerzeichenEinfuegen` ist idempotent – bereits gesetzte geschützte Leerzeichen (`Chr(160)`) werden von den Suchmustern nicht erneut erfasst, da diese nur normale Leerzeichen treffen. Das Makro kann also bedenkenlos mehrfach ausgeführt werden.
- **`§§`-Muster:** Das Suchmuster für `§` greift auch auf `§§` (Paragraphenpaare), da Word die Zeichenfolge `§§ 1` korrekt als zwei aufeinanderfolgende Matches behandelt.
