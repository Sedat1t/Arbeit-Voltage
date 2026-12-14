"""Import der Excel-Liste (erstmalig oder später zum Ergänzen neuer Einträge).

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


def lese_excel(datei):
    """Liest die Excel-Liste und gibt die Zeilen als Liste von Dicts zurück."""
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

    zeilen = []
    for nr, werte in enumerate(ws.iter_rows(min_row=kopf + 1, values_only=True),
                               start=kopf + 1):
        r = {feld: text(werte[i]) if i < len(werte) else ""
             for feld, i in idx.items()}
        for feld in SPALTEN.values():
            r.setdefault(feld, "")
        if r["code"]:
            r["nr"] = nr
            zeilen.append(r)
    if not zeilen:
        raise ImportFehler("In der Tabelle wurden keine Standorte gefunden.")
    return zeilen


def _norm(text_):
    return " ".join((text_ or "").lower().split())


def plane(conn, zeilen, STATUS):
    """Ermittelt je Excel-Zeile, was passieren würde, ohne etwas zu speichern.
    Nur Neues wird ergänzt: bestehende Standorte und Vorgänge bleiben unverändert;
    ein Vorgang gilt als vorhanden, wenn der Standort schon einen Vorgang mit
    gleichem Fehlerbild hat."""
    stand = {}  # code.upper() -> Zustand des Standorts (DB + bisher geplant)
    plan = []
    for r in zeilen:
        code = r["code"]
        key = code.upper()
        if key not in stand:
            s = conn.execute("SELECT * FROM standort WHERE code=? COLLATE NOCASE",
                             (code,)).fetchone()
            if s:
                beschr = {_norm(v[0]) for v in conn.execute(
                    "SELECT beschreibung FROM vorgang WHERE standort_id=?", (s["id"],))}
                stand[key] = {"neu": False, "code": s["code"], "name": s["name"],
                              "archiviert": bool(s["archiviert"]),
                              "beschreibungen": beschr, "angelegt": False}
            else:
                stand[key] = {"neu": True, "code": code, "name": r["name"],
                              "archiviert": False, "beschreibungen": set(),
                              "angelegt": False}
        st = stand[key]

        if r["behoben"].lower() == "ja":
            status = STATUS[2]
        elif r["ticket_id"]:
            status = STATUS[1]
        else:
            status = STATUS[0]
        beschreibung = r["fehlerbild"] or "(in Excel kein Fehlerbild angegeben)"
        p = {"r": r, "code": st["code"], "name": st["name"] or r["name"],
             "beschreibung": beschreibung, "status": status,
             "standort_neu": st["neu"] and not st["angelegt"],
             "aktion": "vorgang", "grund": ""}
        inhalt = any(r[f] for f in ("fehlerbild", "ticket", "ticket_id",
                                    "update", "beobachtung"))
        if st["archiviert"]:
            p["aktion"], p["grund"] = "ueberspringen", "Standort ist archiviert"
        elif not inhalt and st["beschreibungen"]:
            p["aktion"], p["grund"] = "ueberspringen", "keine Angaben zum Problem"
        elif _norm(beschreibung) in st["beschreibungen"]:
            p["aktion"], p["grund"] = ("ueberspringen",
                                       "gleiches Fehlerbild schon vorhanden")
        else:
            st["beschreibungen"].add(_norm(beschreibung))
        if st["neu"]:
            st["angelegt"] = True
        plan.append(p)
    return plan


def ausfuehren(conn, plan, jetzt, heute, STATUS):
    st = {"standorte": 0, "vorgaenge": 0, "uebersprungen": 0,
          STATUS[0]: 0, STATUS[1]: 0, STATUS[2]: 0}
    neu_angelegt = set()
    for p in plan:
        r = p["r"]
        s = conn.execute("SELECT * FROM standort WHERE code=? COLLATE NOCASE",
                         (p["code"],)).fetchone()
        if s is None:
            sid = conn.execute(
                "INSERT INTO standort(code,name,kommentar,angelegt_am) VALUES (?,?,?,?)",
                (p["code"], r["name"], r["kommentar"], jetzt)).lastrowid
            st["standorte"] += 1
            neu_angelegt.add(sid)
        else:
            sid = s["id"]
            if sid in neu_angelegt:
                # Standort wurde in diesem Import angelegt: Angaben ergänzen
                kommentar = s["kommentar"]
                if r["kommentar"] and r["kommentar"] not in kommentar:
                    kommentar = (kommentar + "\n" + r["kommentar"]).strip()
                conn.execute("UPDATE standort SET name=?, kommentar=? WHERE id=?",
                             (s["name"] or r["name"], kommentar, sid))
        if p["aktion"] != "vorgang":
            st["uebersprungen"] += 1
            continue
        vid = conn.execute(
            "INSERT INTO vorgang(standort_id,beschreibung,ticket,ticket_id,status,"
            "seit,angelegt_am) VALUES (?,?,?,?,?,?,?)",
            (sid, p["beschreibung"], r["ticket"], r["ticket_id"], p["status"],
             None, jetzt)).lastrowid
        teile = []
        if r["update"]:
            teile.append("Update: " + r["update"])
        if r["beobachtung"]:
            teile.append("Beobachtung: " + r["beobachtung"])
        teile.append("(aus Excel importiert)")
        conn.execute(
            "INSERT INTO historie(vorgang_id,datum,status_alt,status_neu,kommentar,"
            "erfasst_am) VALUES (?,?,?,?,?,?)",
            (vid, heute, None, p["status"], "\n".join(teile), jetzt))
        st["vorgaenge"] += 1
        st[p["status"]] += 1
    return st
