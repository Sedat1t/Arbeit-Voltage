# Voltage-Tool

Lokales Web-Tool: welcher Standort hat welches Problem, seit wann, und was ist der aktuelle Stand.

## Starten
1. Einmalig **Python 3** installieren (https://www.python.org/downloads/, beim Installieren „Add python.exe to PATH“ anhaken).
2. Doppelklick auf **`start.bat`**. Der Browser öffnet sich automatisch (http://127.0.0.1:5055).
   Beim allerersten Start richtet das Skript eine eigene Umgebung im Ordner `.venv` ein und lädt Flask und openpyxl (einmalig Internet nötig, ca. 1 Minute).
3. Beenden: das schwarze Konsolenfenster schließen.
4. Nach einem Update einfach wieder `start.bat` doppelklicken: läuft noch eine ältere Version, wird sie automatisch ersetzt. Die aktuelle Versionsnummer steht unten auf jeder Seite.

Nochmaliger Doppelklick, während das Tool läuft, öffnet nur den Browser erneut.

## Excel-Import
Menü **Import**: Excel-Liste auswählen → „Einlesen & prüfen“ zeigt eine Vorschau → „Vorgänge importieren“.
Der Import ist jederzeit möglich und **ergänzt nur Neues**: neue Standorte und neue Vorgänge werden angelegt. Hat ein Standort schon einen Vorgang mit gleichem Fehlerbild, wird die Zeile übersprungen. Bestehende Daten und Verläufe bleiben unverändert.

| Excel-Spalte | im Tool |
|---|---|
| Standort, Name, Kommentar | Standort |
| Fehlerbild, Ticket, Ticket ID | Vorgang (Problem, Ticket-Info, Ticket-ID) |
| Sind die Probleme behoben | Status: „Ja“ → *Problem wurde behoben*; „Nein“ + Ticket-ID → *Problem wird behoben*; sonst → *Problem besteht* |
| Update, Beobachtung | erster Eintrag im Verlauf |

„Besteht seit“ ist bei importierten Vorgängen leer („unbekannt“), weil die Excel kein Datum hatte. Es lässt sich je Vorgang nachtragen.

## Daten & Backup
- Alle Daten liegen in **`daten.db`** in diesem Ordner. Eine Kopie dieser Datei ist das vollständige Backup.
- Menü **Export**: Excel (Übersicht, Standorte, Vorgänge, kompletter Verlauf) oder CSV (eine Zeile je Vorgang).

## Bedienung kurz
- **Übersicht**: alle offenen Vorgänge; Filter nach Status und Suchfeld. Klick auf eine Zeile öffnet den Vorgang.
- **Zusatz bei „Problem wird behoben“**: *Verzögerung* (Ticket ist angelegt, kann aber nicht unmittelbar bearbeitet werden) oder *Ohne Erfolg* (es gab bereits ein Ticket, das ohne Erfolg blieb). Das Feld erscheint nur bei diesem Status, wird im Verlauf festgehalten und lässt sich in der Übersicht filtern (↳ Verzögerung / ↳ Ohne Erfolg).
- **Vorgang**: Status ändern mit Datum und Pflicht-Kommentar. Wer den Status unverändert lässt, erfasst nur einen neuen Stand. Rechts steht der Verlauf. Jeder Eintrag lässt sich über „Bearbeiten“ korrigieren (Status, Datum, Kommentar) oder löschen; der aktuelle Status des Vorgangs wird danach automatisch aus dem Verlauf neu bestimmt. Der letzte verbleibende Eintrag kann nicht gelöscht werden.
- **+ Neuer Vorgang**: Standort-ID tippen (mit Vorschlagsliste). „Speichern & nächsten erfassen“ für mehrere hintereinander.
- **Standorte**: anlegen, bearbeiten, archivieren. Archivierte Standorte verschwinden aus der Übersicht, bleiben aber unter Standorte → „Archiviert“ erhalten und lassen sich wieder aktivieren.
- **Batch → Mehrere Standorte suchen**: viele Standort-IDs auf einmal einfügen (aus Excel, E-Mail …). Zeigt alle Vorgänge dieser Standorte mit Status und aktuellem Stand, und welche IDs es nicht gibt.
- **Batch → Mehrere Vorgänge anlegen**: je Zeile `Standort-ID` · optional `Problem` · optional `Ticket-ID` (aus Excel kopiert mit Tab, sonst mit `;` getrennt). Status, „Besteht seit“, Ticket-Info und Kommentar gelten für alle. Erst „Prüfen“ zeigt eine Vorschau mit Warnungen (z. B. Standort unbekannt, hat schon offenen Vorgang), dann „Vorgänge anlegen“.
- **Standort-ID kopieren**: Das kleine Kopier-Symbol vor jeder Standort-ID (Übersicht, Standorte, Batch-Suche, Standort- und Vorgangsseite) legt die ID in die Zwischenablage. In der Übersicht kopiert „Alle … Standort-IDs kopieren“ alle IDs der aktuellen Liste, eine pro Zeile – passend für Excel oder die Batch-Suche.
