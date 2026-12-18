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
Menü **Import**: Datei auswählen → „Einlesen & prüfen“ zeigt eine Vorschau → importieren. Das Format wird automatisch erkannt:

- **Projekt-Liste** (wie die ursprüngliche Voltage-Excel, Zuordnung siehe Tabelle unten). Hat ein Standort schon einen Vorgang mit gleichem Fehlerbild, wird die Zeile übersprungen.
- **Alarmliste** (z. B. `CurrentAlarms….xlsx` mit Spalte „MO Name“ wie `DO0128_Bergkamen-Ruenthe-89_73506681`). Alle Alarme eines Standorts werden zu einem Eintrag zusammengefasst. Unbekannte Standorte werden neu angelegt; hat ein Standort schon einen offenen Vorgang, wird er übersprungen. Problem, Status und „Besteht seit“ (Datum aus dem Dateinamen) lassen sich als Vorgabe für alle setzen.

**Einzelprüfung** (Häkchen beim Import): Vor dem Speichern erscheint jeder Standort als Karteikarte. Dort kannst du Problem, Status, Zusatz, Datum, Ticket und Kommentar anpassen und „Übernehmen“ (Strg+Enter) oder „Überspringen – trifft nicht zu“ (Alt+S) wählen. Am Ende zeigt eine Zusammenfassung alle Entscheidungen, jede lässt sich noch ändern; erst „Jetzt importieren“ speichert.

Bestehende Standorte, Vorgänge und Verläufe bleiben beim Import immer unverändert (nur ein leerer Standort-Name wird ergänzt).

| Excel-Spalte | im Tool |
|---|---|
| Standort, Name, Kommentar | Standort |
| Fehlerbild, Ticket, Ticket ID | Vorgang (Problem, Ticket-Info, Ticket-ID) |
| Sind die Probleme behoben | Status: „Ja“ → *Problem wurde behoben*; „Nein“ + Ticket-ID → *Problem wird behoben*; sonst → *Problem besteht* |
| Update, Beobachtung | erster Eintrag im Verlauf |

„Besteht seit“ ist bei importierten Vorgängen leer („unbekannt“), weil die Excel kein Datum hatte. Es lässt sich je Vorgang nachtragen.

## Daten & Backup
- Alle Daten liegen in **`daten.db`** in diesem Ordner. Eine Kopie dieser Datei ist das vollständige Backup. Zusätzlich legt das Tool bei jedem Start (einmal pro Tag) automatisch eine Kopie in `backups/` an; die letzten 10 bleiben erhalten. Zum Zurückspielen: Tool schließen, gewünschte Kopie als `daten.db` in den Projektordner kopieren.
- Menü **Export**: Excel (Übersicht, Standorte, Vorgänge, kompletter Verlauf) oder CSV (eine Zeile je Vorgang).

## Bedienung kurz
- **Übersicht**: alle offenen Vorgänge; Filter nach Status und Suchfeld. Klick auf eine Zeile öffnet den Vorgang.
- **Zusatz bei „Problem wird behoben“**: *Verzögerung* (Ticket ist angelegt, kann aber nicht unmittelbar bearbeitet werden) *Ohne Erfolg* (es gab bereits ein Ticket, das ohne Erfolg blieb) oder *Unter Beobachtung* (scheint behoben, wird aber beobachtet, weil es wieder auftreten kann). Das Feld erscheint nur bei diesem Status, wird im Verlauf festgehalten und lässt sich in der Übersicht filtern (↳ Verzögerung / ↳ Ohne Erfolg / ↳ Unter Beobachtung).
- **Vorgang**: Status ändern mit Datum und Pflicht-Kommentar. Wer den Status unverändert lässt, erfasst nur einen neuen Stand. Rechts steht der Verlauf. Jeder Eintrag lässt sich über „Bearbeiten“ korrigieren (Status, Datum, Kommentar) oder löschen; der aktuelle Status des Vorgangs wird danach automatisch aus dem Verlauf neu bestimmt. Der letzte verbleibende Eintrag kann nicht gelöscht werden.
- **+ Neuer Vorgang**: Standort-ID tippen (mit Vorschlagsliste). „Speichern & nächsten erfassen“ für mehrere hintereinander.
- **Standorte**: anlegen, bearbeiten, archivieren. Archivierte Standorte verschwinden aus der Übersicht, bleiben aber unter Standorte → „Archiviert“ erhalten und lassen sich wieder aktivieren.
- **Batch → Mehrere Standorte suchen**: viele Standort-IDs auf einmal einfügen (aus Excel, E-Mail …). Zeigt alle Vorgänge dieser Standorte mit Status und aktuellem Stand, und welche IDs es nicht gibt.
- **Batch → Mehrere Vorgänge anlegen**: je Zeile `Standort-ID` · optional `Problem` · optional `Ticket-ID` (aus Excel kopiert mit Tab, sonst mit `;` getrennt). Status, „Besteht seit“, Ticket-Info und Kommentar gelten für alle. Erst „Prüfen“ zeigt eine Vorschau mit Warnungen (z. B. Standort unbekannt, hat schon offenen Vorgang), dann „Vorgänge anlegen“.
- **Standort-ID kopieren**: Das kleine Kopier-Symbol vor jeder Standort-ID (Übersicht, Standorte, Batch-Suche, Standort- und Vorgangsseite) legt die ID in die Zwischenablage. In der Übersicht kopiert „Alle … Standort-IDs kopieren“ alle IDs der aktuellen Liste, eine pro Zeile – passend für Excel oder die Batch-Suche.
- **Ticket-ID kopieren**: Das Kopier-Symbol vor jeder Ticket-ID kopiert sie. „Alle Ticket-IDs kopieren“ in der Übersicht kopiert alle Ticket-IDs der gefilterten Liste, eine pro Zeile.
- **Rechtsklick-Menü in der Übersicht**: Rechtsklick auf eine Zeile öffnet ein Schnellmenü (Vorgang/Standort öffnen, neuer Vorgang, IDs kopieren, Status ändern mit Kommentar-Abfrage).
- **Standort- und Vorgangsseite zusammengelegt**: Hat ein Standort genau einen Vorgang, öffnet sich direkt die Vorgangsseite; dort stehen unten auch die Standortdaten (bearbeiten, archivieren, weiterer Vorgang). Die Standortseite mit Liste erscheint nur noch bei mehreren Vorgängen.
- **SQL**: Reiter für eigene SQL-Abfragen auf `daten.db`. Nur lesend (SELECT), Änderungen an den Daten sind dort nicht möglich. Höchstens 1000 Zeilen werden angezeigt.
- **Einzelprüfung**: Beim Wechsel auf eine Karte wird die Standort-ID automatisch in die Zwischenablage kopiert; eine kurze Animation zeigt den Kartenwechsel an.
- **Stand vor / Rückfälle**: Die Spalte „Stand vor“ zeigt, wie viele Tage der letzte Verlaufseintrag her ist (ab 14 Tagen rot bei offenen Vorgängen); Klick auf die Überschrift sortiert danach. Das Abzeichen ↻N am Standort zählt, wie oft ein Problem nach einer Behebung wieder aufgetreten ist; der Filter „↻ Rückfälle“ zeigt die offenen Vorgänge dieser Standorte.
