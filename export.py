"""Export als Excel (vollständiges Backup) und CSV (Übersicht, eine Zeile je Vorgang)."""
import csv
import io
from datetime import datetime

from openpyxl import Workbook
from openpyxl.styles import Alignment, Font, PatternFill
from openpyxl.utils import get_column_letter

UEBERSICHT_SQL = """
SELECT s.code, s.name, v.beschreibung, v.status, v.zusatz, v.seit, v.ticket, v.ticket_id,
  (SELECT h.datum FROM historie h WHERE h.vorgang_id=v.id
     ORDER BY h.datum DESC, h.id DESC LIMIT 1) AS letzt_datum,
  (SELECT h.kommentar FROM historie h WHERE h.vorgang_id=v.id
     ORDER BY h.datum DESC, h.id DESC LIMIT 1) AS letzt_kommentar,
  s.kommentar AS standort_kommentar,
  CASE s.archiviert WHEN 1 THEN 'Ja' ELSE 'Nein' END AS archiviert
FROM standort s LEFT JOIN vorgang v ON v.standort_id = s.id
ORDER BY s.archiviert, s.code, v.id
"""
UEBERSICHT_KOPF = ["Standort", "Name", "Problem", "Status", "Zusatz", "Besteht seit",
                   "Ticket", "Ticket ID", "Letzter Stand (Datum)",
                   "Letzter Kommentar", "Standort-Kommentar", "Archiviert"]
DATUMS_SPALTEN = {"seit", "letzt_datum", "datum", "archiviert_am"}


def _de(wert, feld):
    """ISO-Datum -> TT.MM.JJJJ für die Lesbarkeit in Excel."""
    if wert and feld in DATUMS_SPALTEN:
        try:
            return datetime.fromisoformat(wert).strftime("%d.%m.%Y")
        except ValueError:
            return wert
    return wert


def _zeilen(conn, sql):
    cur = conn.execute(sql)
    felder = [d[0] for d in cur.description]
    return felder, [[_de(r[f], f) for f in felder] for r in cur.fetchall()]


def _blatt(wb, titel, kopf, zeilen, breiten=None):
    ws = wb.create_sheet(titel)
    ws.append(kopf)
    for z in zeilen:
        ws.append(["" if w is None else w for w in z])
    for zelle in ws[1]:
        zelle.font = Font(bold=True, color="FFFFFF")
        zelle.fill = PatternFill("solid", fgColor="334155")
    ws.freeze_panes = "A2"
    ws.auto_filter.ref = ws.dimensions
    for i, k in enumerate(kopf, 1):
        laenge = max([len(str(k))] + [min(len(str(z[i - 1] or "")), 60) for z in zeilen])
        ws.column_dimensions[get_column_letter(i)].width = (
            breiten.get(k) if breiten and k in breiten else max(10, laenge + 2))
    for zeile in ws.iter_rows(min_row=2):
        for zelle in zeile:
            zelle.alignment = Alignment(vertical="top", wrap_text=True)
            if isinstance(zelle.value, str) and zelle.value.startswith("="):
                zelle.data_type = "s"  # sonst speichert openpyxl den Text als Formel


def excel(conn):
    wb = Workbook()
    wb.remove(wb.active)
    _, zeilen = _zeilen(conn, UEBERSICHT_SQL)
    _blatt(wb, "Übersicht", UEBERSICHT_KOPF, zeilen)
    for titel, sql in [
        ("Standorte", "SELECT * FROM standort ORDER BY code"),
        ("Vorgänge", "SELECT v.id, s.code AS standort, v.beschreibung, v.status, v.zusatz, "
                     "v.seit, v.ticket, v.ticket_id, v.angelegt_am "
                     "FROM vorgang v JOIN standort s ON s.id=v.standort_id "
                     "ORDER BY s.code, v.id"),
        ("Historie", "SELECT h.id, h.vorgang_id, s.code AS standort, h.datum, "
                     "h.status_alt, h.status_neu, h.zusatz_alt, h.zusatz_neu, h.kommentar, h.erfasst_am, h.bearbeitet_am "
                     "FROM historie h JOIN vorgang v ON v.id=h.vorgang_id "
                     "JOIN standort s ON s.id=v.standort_id "
                     "ORDER BY s.code, h.vorgang_id, h.datum, h.id"),
    ]:
        felder, zeilen = _zeilen(conn, sql)
        _blatt(wb, titel, felder, zeilen)
    buf = io.BytesIO()
    wb.save(buf)
    buf.seek(0)
    return buf


def csv_datei(conn):
    """Semikolon-getrennt mit BOM, damit Excel (deutsch) Umlaute und Spalten erkennt."""
    _, zeilen = _zeilen(conn, UEBERSICHT_SQL)
    text = io.StringIO()
    w = csv.writer(text, delimiter=";", quoting=csv.QUOTE_MINIMAL)
    w.writerow(UEBERSICHT_KOPF)
    for z in zeilen:
        w.writerow(["" if x is None else x for x in z])
    return io.BytesIO(text.getvalue().encode("utf-8-sig"))
