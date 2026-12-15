"""Import der Excel-Liste (erstmalig oder später zum Ergänzen neuer Einträge).

Zuordnung der Excel-Spalten:
  Standort, Name, Kommentar             -> Standort
  Fehlerbild, Ticket, Ticket ID         -> Vorgang (Beschreibung, Ticket-Info, Ticket-ID)
  Sind die Probleme behoben             -> Status des Vorgangs:
        Ja                         -> Problem wurde behoben
        Nein + Ticket-ID vorhanden -> Problem wird behoben
        sonst                      -> Problem besteht
  Update, Beobachtung                   -> erster Eintrag in der Historie

Zweites Format: Alarmliste (z. B. CurrentAlarms....xlsx) mit Spalte "MO Name"
im Aufbau "DO0128_Bergkamen-Ruenthe-89_73506681" (Standort-ID_Name_Nummer).
Alle Alarme eines Standorts werden zu einem Eintrag zusammengefasst.

Beide Formate werden zu "Karten" (je ein neuer Vorgang) aufbereitet. Die Karten
können vor dem Speichern einzeln geprüft und geändert werden (Einzelprüfung).
"""
import re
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


MO_SPALTE = "mo name"
ID_MUSTER = re.compile(r"^\s*([A-Za-z]{2}\d{4})(?:[_\s-]+(.*))?$")


def lese_datei(datei, dateiname=""):
    """Erkennt das Format und liest die Datei.
    Rückgabe: {"format": "projekt"|"alarm", "zeilen"/"gruppen": ..., ...}"""
    try:
        wb = load_workbook(datei, data_only=True)
    except Exception as e:  # noqa: BLE001
        raise ImportFehler(f"Die Datei konnte nicht gelesen werden: {e}")
    for blatt in wb.worksheets:
        kopf, idx = finde_kopf(blatt)
        if kopf:
            return {"format": "projekt", "zeilen": _projekt_zeilen(blatt, kopf, idx)}
    for blatt in wb.worksheets:
        kopf = _finde_alarm_kopf(blatt)
        if kopf:
            gruppen, fehlerhaft = _alarm_gruppen(blatt, *kopf)
            return {"format": "alarm", "gruppen": gruppen, "fehlerhaft": fehlerhaft,
                    "listen_datum": datum_aus_dateiname(dateiname)}
    raise ImportFehler("Unbekanntes Format: Es wurde weder eine Projekt-Liste (Spalten "
                       "„Standort“ und „Fehlerbild“) noch eine Alarmliste (Spalte "
                       "„MO Name“) gefunden.")


def mit_kennung(name, code):
    """Hängt wie in der Projekt-Liste „ - KENNUNG“ an den Namen an (falls noch nicht da)."""
    if not name or name.upper().rstrip().endswith(code.upper()):
        return name
    return f"{name} - {code}"


def datum_aus_dateiname(name):
    """CurrentAlarms20261215122242492.xlsx -> 2026-12-15"""
    m = re.search(r"(20\d{2})(\d{2})(\d{2})", name or "")
    if m:
        try:
            return date(int(m[1]), int(m[2]), int(m[3])).isoformat()
        except ValueError:
            pass
    return None


def _finde_alarm_kopf(ws):
    for nr, werte in enumerate(ws.iter_rows(min_row=1, max_row=40, values_only=True),
                               start=1):
        namen = [text(w) for w in werte]
        if MO_SPALTE in [n.lower() for n in namen]:
            mo = [n.lower() for n in namen].index(MO_SPALTE)
            weitere = {i: n for i, n in enumerate(namen) if n and i != mo}
            return nr, mo, weitere
    return None


def _alarm_gruppen(ws, kopf, mo, weitere):
    gruppen, fehlerhaft = {}, []
    for nr, werte in enumerate(ws.iter_rows(min_row=kopf + 1, values_only=True),
                               start=kopf + 1):
        mo_name = text(werte[mo]) if mo < len(werte) else ""
        if not mo_name:
            continue
        m = ID_MUSTER.match(mo_name)
        if not m:
            fehlerhaft.append({"nr": nr, "mo": mo_name})
            continue
        code = m[1].upper()
        teile = mo_name.split("_")
        name = mit_kennung(teile[1].strip() if len(teile) >= 2 else "", code)
        g = gruppen.setdefault(code, {"code": code, "name": name, "anzahl": 0,
                                      "mo_namen": [], "details": []})
        g["anzahl"] += 1
        if mo_name not in g["mo_namen"]:
            g["mo_namen"].append(mo_name)
        detail = {weitere[i]: text(werte[i]) for i in weitere
                  if i < len(werte) and text(werte[i])}
        if detail and len(g["details"]) < 20:
            g["details"].append(detail)
    return list(gruppen.values()), fehlerhaft


def plane_alarm(conn, gruppen, STATUS):
    """Je Standort der Alarmliste: neu anlegen, neuer Vorgang oder überspringen.
    Übersprungen wird, wenn der Standort schon einen offenen Vorgang hat
    (Alarm ist dann bereits erfasst) oder archiviert ist."""
    plan = []
    for g in gruppen:
        p = {"code": g["code"], "name": g["name"], "anzahl": g["anzahl"],
             "mo_namen": g["mo_namen"], "details": g["details"], "standort_neu": False,
             "aktion": "vorgang", "grund": "", "bisher": []}
        s = conn.execute("SELECT * FROM standort WHERE code=? COLLATE NOCASE",
                         (g["code"],)).fetchone()
        if s is None:
            p["standort_neu"] = True
        else:
            p["code"], p["name"] = s["code"], s["name"] or g["name"]
            vorgaenge = conn.execute(
                "SELECT beschreibung, status, zusatz FROM vorgang WHERE standort_id=? "
                "ORDER BY id DESC", (s["id"],)).fetchall()
            p["bisher"] = [f"{v['beschreibung']} – {v['status']}"
                           + (f" ({v['zusatz']})" if v["zusatz"] else "")
                           for v in vorgaenge]
            offen = [v for v in vorgaenge if v["status"] in STATUS[:2]]
            if s["archiviert"]:
                p["aktion"], p["grund"] = "ueberspringen", "Standort ist archiviert"
            elif offen:
                p["aktion"], p["grund"] = ("ueberspringen", "hat schon offenen Vorgang: "
                                           + ", ".join(v["beschreibung"] for v in offen))
            elif vorgaenge:
                p["grund"] = "Problem wieder aufgetreten (früher schon behoben)"
        plan.append(p)
    return plan


def karten_alarm(plan, dateiname, listen_datum, heute):
    karten = []
    for p in plan:
        if p["aktion"] != "vorgang":
            continue
        info = [f"{p['anzahl']} Alarm{'e' if p['anzahl'] != 1 else ''} in der Liste"]
        info += [f"MO: {m}" for m in p["mo_namen"]]
        for d in p["details"][:5]:
            info.append(" · ".join(f"{k}: {v}" for k, v in d.items()))
        if p["grund"]:
            info.append(p["grund"])
        info += [f"Bisher: {b}" for b in p["bisher"]]
        karten.append({
            "code": p["code"], "name": p["name"], "standort_neu": p["standort_neu"],
            "standort_kommentar": "", "beschreibung": "", "beschreibung_auto": True,
            "status": "Problem besteht", "zusatz": "", "seit": listen_datum or heute,
            "ticket": "", "ticket_id": "",
            "verlauf_kommentar": f"Aus Alarmliste importiert ({dateiname}, "
                                 f"{p['anzahl']} Alarm{'e' if p['anzahl'] != 1 else ''})",
            "verlauf_datum": listen_datum or heute, "info": info,
        })
    return karten


def _projekt_zeilen(ws, kopf, idx):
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


def karten_projekt(plan, heute):
    karten = []
    for p in plan:
        if p["aktion"] != "vorgang":
            continue
        r = p["r"]
        teile = []
        if r["update"]:
            teile.append("Update: " + r["update"])
        if r["beobachtung"]:
            teile.append("Beobachtung: " + r["beobachtung"])
        teile.append("(aus Excel importiert)")
        info = [f"Excel-Zeile {r['nr']}"]
        if r["behoben"]:
            info.append(f"Sind die Probleme behoben: {r['behoben']}")
        karten.append({
            "code": p["code"], "name": p["name"], "standort_neu": p["standort_neu"],
            "standort_kommentar": r["kommentar"], "beschreibung": p["beschreibung"],
            "beschreibung_auto": False, "status": p["status"], "zusatz": "",
            "seit": "", "ticket": r["ticket"], "ticket_id": r["ticket_id"],
            "verlauf_kommentar": "\n".join(teile), "verlauf_datum": heute,
            "info": info,
        })
    return karten


def speichere_karten(conn, karten, jetzt, heute, STATUS, zusatz_fuer, parse_datum):
    """Legt für jede Karte (falls nötig) den Standort und einen Vorgang an.
    Doppelte (gleicher Standort + gleiches Problem schon offen) werden übersprungen."""
    st = {"standorte": 0, "vorgaenge": 0, "uebersprungen": 0,
          STATUS[0]: 0, STATUS[1]: 0, STATUS[2]: 0}
    neu_angelegt = set()
    for k in karten:
        code = (k.get("code") or "").strip()
        beschreibung = " ".join((k.get("beschreibung") or "").split())
        status = k.get("status") if k.get("status") in STATUS else STATUS[0]
        if not code or not beschreibung:
            st["uebersprungen"] += 1
            continue
        s = conn.execute("SELECT * FROM standort WHERE code=? COLLATE NOCASE",
                         (code,)).fetchone()
        name = mit_kennung((k.get("name") or "").strip(), code)
        skommentar = (k.get("standort_kommentar") or "").strip()
        if s is None:
            sid = conn.execute(
                "INSERT INTO standort(code,name,kommentar,angelegt_am) VALUES (?,?,?,?)",
                (code, name, skommentar, jetzt)).lastrowid
            neu_angelegt.add(sid)
            st["standorte"] += 1
        else:
            sid = s["id"]
            if name and not s["name"]:  # leeren Namen ergänzen, sonst nichts ändern
                conn.execute("UPDATE standort SET name=? WHERE id=?", (name, sid))
            if sid in neu_angelegt and skommentar and skommentar not in s["kommentar"]:
                conn.execute("UPDATE standort SET kommentar=? WHERE id=?",
                             ((s["kommentar"] + "\n" + skommentar).strip(), sid))
            doppelt = any(_norm(v[0]) == _norm(beschreibung) for v in conn.execute(
                "SELECT beschreibung FROM vorgang WHERE standort_id=? AND status IN "
                "(?,?)", (sid, STATUS[0], STATUS[1])))
            if doppelt and status in STATUS[:2]:
                st["uebersprungen"] += 1
                continue
        zusatz = zusatz_fuer(status, k.get("zusatz"))
        seit = parse_datum(k.get("seit")) if k.get("seit") else None
        vid = conn.execute(
            "INSERT INTO vorgang(standort_id,beschreibung,ticket,ticket_id,status,"
            "zusatz,seit,angelegt_am) VALUES (?,?,?,?,?,?,?,?)",
            (sid, beschreibung, (k.get("ticket") or "").strip(),
             (k.get("ticket_id") or "").strip(), status, zusatz, seit, jetzt)).lastrowid
        kommentar = (k.get("verlauf_kommentar") or "").strip() or "Importiert"
        conn.execute(
            "INSERT INTO historie(vorgang_id,datum,status_alt,status_neu,zusatz_neu,"
            "kommentar,erfasst_am) VALUES (?,?,?,?,?,?,?)",
            (vid, parse_datum(k.get("verlauf_datum")) or heute, None, status, zusatz,
             kommentar, jetzt))
        st["vorgaenge"] += 1
        st[status] += 1
    return st
