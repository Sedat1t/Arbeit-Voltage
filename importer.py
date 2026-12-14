"""Einmaliger Import der bisherigen Excel-Liste.

Zuordnung der Excel-Spalten:
  Standort, Name, Kommentar             -> Standort
  Fehlerbild, Ticket, Ticket ID         -> Vorgang (Beschreibung, Ticket-Info, Ticket-ID)
  Sind die Probleme behoben             -> Status des Vorgangs:
        Ja                         -> Problem wurde behoben
        Nein + Ticket-ID vorhanden -> Problem wird behoben
        sonst                      -> Problem besteht
  Update, Beobachtung                   -> erster Eintrag in der Historie
"""
from datetime import date, datetime

from openpyxl import load_workbook

SPALTEN = {
    "standort": "code",
    "name": "name",
    "fehlerbild": "fehlerbild",
    "sind die probleme behoben": "behoben",
    "ticket": "ticket",
    "ticket id": "ticket_id",
    "update": "update",
    "beobachtung": "beobachtung",
    "kommentar": "kommentar",
}


class ImportFehler(Exception):
    pass


def text(wert):
    if wert is None:
        return ""
    if isinstance(wert, datetime):
        return wert.strftime("%d.%m.%Y %H:%M").replace(" 00:00", "")
    if isinstance(wert, date):
        return wert.strftime("%d.%m.%Y")
    s = " ".join(str(wert).split())  # Mehrfach-Leerzeichen/Zeilenumbrüche glätten
    return "" if s in ("/", "-") else s


def finde_kopf(ws):
    for nr, werte in enumerate(ws.iter_rows(min_row=1, max_row=15,
                                            values_only=True), start=1):
        idx = {}
        for spalte, wert in enumerate(werte):
            key = text(wert).lower()
            if key in SPALTEN and SPALTEN[key] not in idx:
                idx[SPALTEN[key]] = spalte
        if "code" in idx and "fehlerbild" in idx:
            return nr, idx
    return None, None


def importiere(conn, datei, STATUS, jetzt, heute):
    try:
        wb = load_workbook(datei, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise ImportFehler(f"Die Datei konnte nicht gelesen werden: {e}")

    ws, kopf, idx = None, None, None
    for blatt in wb.worksheets:
        kopf, idx = finde_kopf(blatt)
        if kopf:
            ws = blatt
            break
    if not ws:
        raise ImportFehler("Keine Tabelle mit den Spalten „Standort“ und "
                           "„Fehlerbild“ gefunden.")

    st = {"standorte": 0, "vorgaenge": 0, STATUS[0]: 0, STATUS[1]: 0, STATUS[2]: 0}
    for werte in ws.iter_rows(min_row=kopf + 1, values_only=True):
        r = {feld: text(werte[i]) if i < len(werte) else ""
             for feld, i in idx.items()}
        for feld in SPALTEN.values():
            r.setdefault(feld, "")
        code = r["code"]
        if not code:
            continue

        s = conn.execute("SELECT * FROM standort WHERE code=?", (code,)).fetchone()
        if s is None:
            sid = conn.execute(
                "INSERT INTO standort(code,name,kommentar,angelegt_am) VALUES (?,?,?,?)",
                (code, r["name"], r["kommentar"], jetzt)).lastrowid
            st["standorte"] += 1
            hat_vorgang = False
        else:  # Standort kommt mehrfach vor: ergänzen statt doppelt anlegen
            sid = s["id"]
            name = s["name"] or r["name"]
            kommentar = s["kommentar"]
            if r["kommentar"] and r["kommentar"] not in kommentar:
                kommentar = (kommentar + "\n" + r["kommentar"]).strip()
            conn.execute("UPDATE standort SET name=?, kommentar=? WHERE id=?",
                         (name, kommentar, sid))
            hat_vorgang = conn.execute(
                "SELECT 1 FROM vorgang WHERE standort_id=?", (sid,)).fetchone()

        inhalt = any(r[f] for f in ("fehlerbild", "ticket", "ticket_id",
                                    "update", "beobachtung"))
        if not inhalt and hat_vorgang:
            continue

        if r["behoben"].lower() == "ja":
            status = STATUS[2]
        elif r["ticket_id"]:
            status = STATUS[1]
        else:
            status = STATUS[0]

        vid = conn.execute(
            "INSERT INTO vorgang(standort_id,beschreibung,ticket,ticket_id,status,"
            "seit,angelegt_am) VALUES (?,?,?,?,?,?,?)",
            (sid, r["fehlerbild"] or "(in Excel kein Fehlerbild angegeben)",
             r["ticket"], r["ticket_id"], status, None, jetzt)).lastrowid
        teile = []
        if r["update"]:
            teile.append("Update: " + r["update"])
        if r["beobachtung"]:
            teile.append("Beobachtung: " + r["beobachtung"])
        teile.append("(aus Excel importiert)")
        conn.execute(
            "INSERT INTO historie(vorgang_id,datum,status_alt,status_neu,kommentar,"
            "erfasst_am) VALUES (?,?,?,?,?,?)",
            (vid, heute, None, status, "\n".join(teile), jetzt))
        st["vorgaenge"] += 1
        st[status] += 1

    if st["standorte"] == 0:
        raise ImportFehler("In der Tabelle wurden keine Standorte gefunden.")
    return st
